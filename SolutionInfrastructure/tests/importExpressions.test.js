'use strict';
module.exports = ({ test }) => {
const assert = require('assert').strict;
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const ts = require('../node_modules/typescript');
const React = require('../node_modules/react');
const ReactDOM = require('../node_modules/react-dom');
const server = require('../node_modules/react-dom/server');
const generated = require('../../scripts/generated-values');
const base = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure');
const cache = {};
let strings;
vm.runInNewContext(fs.readFileSync(path.join(base, 'loc', 'en-us.js'), 'utf8'), { define: (deps, factory) => { strings = factory(); } });
function load(name) {
  if (cache[name]) { return cache[name]; }
  const filename = path.join(base, name + (name.startsWith('components\\') ? '.tsx' : '.ts'));
  const exports = {};
  cache[name] = exports;
  const compiled = ts.transpileModule(fs.readFileSync(filename, 'utf8'), {
    fileName: filename, compilerOptions: { target: ts.ScriptTarget.ES5, module: ts.ModuleKind.CommonJS, jsx: ts.JsxEmit.React }
  }).outputText;
  vm.runInNewContext(compiled, { exports, Object, Array, JSON, Number, String, Date, Error, Promise, Uint8Array,
    isFinite, console, window: { crypto: { getRandomValues: bytes => require('crypto').randomFillSync(bytes) } },
    require(dependency) {
      if (dependency === 'react') { return React; }
      if (dependency === 'SolutionInfrastructureWebPartStrings') { return strings; }
      if (dependency.endsWith('/generated-values')) { return generated; }
      if (dependency.startsWith('.')) { return load(path.relative(base, path.resolve(path.dirname(filename), dependency))); }
      return require(require.resolve(dependency, { paths: [path.join(__dirname, '..')] }));
    } }, { filename });
  return exports;
}
const engine = load('engine'), data = load('dataEngine');
const copy = value => JSON.parse(JSON.stringify(value));
function fixture(sourceText, csv = false) {
  const solution = engine.blankSolution(), resource = engine.blankResource();
  solution.name = 'Expression Import'; resource.name = 'Entries'; resource.url = 'Lists/Entries';
  const field = (name, type) => Object.assign(engine.blankField(), { id: name.toLowerCase(), internalName: name, title: name, type });
  resource.fields = [field('Code', 'Text'), field('Rank', 'Number'), field('Active', 'Boolean'), field('Status', 'Choice')];
  resource.fields[0].indexed = true; resource.fields[0].enforceUniqueValues = true;
  resource.fields[3].choices = ['Ready'];
  solution.resources = [resource];
  const dataset = { id: 'entries', name: 'Entries', resourceId: resource.id, purpose: 'reference',
    environments: ['Dev'], keyFieldId: 'code', lookupDataSets: {}, rows: [] };
  solution.dataSets = [dataset];
  const source = data.parseDataImport(sourceText, csv), mappings = data.autoDataMapping(source, solution, dataset);
  function expression(fieldId, formula) { Object.assign(mappings.find(mapping => mapping.fieldId === fieldId), { mode: 'expression', expression: formula }); }
  expression('code', '[Source]');
  return { solution, resource, dataset, source, mappings, expression,
    review: (replace = false, choices = []) => data.reviewMappedDataImport(source, mappings, solution, dataset, replace, undefined, choices) };
}
test('CSV and existing-list JSON records share source-only expression mapping and store values rather than formulas', () => {
  for (const csv of [false, true]) {
    const f = fixture(csv ? 'Source,Part [Code]\nA,One\nB,Two\n' : '[{"Source":"A","Part [Code]":"One"},{"Source":"B","Part [Code]":"Two"}]', csv);
    f.expression('$title', '"Ranking-" + ["Part [Code]"] + "-Test"');
    f.expression('rank', '"42"'); f.expression('active', 'LOWER("TRUE")');
    const before = JSON.stringify(f.solution), result = f.review();
    assert.deepEqual(copy(result.rows.map(row => row.values)), [
      { '$title': 'Ranking-One-Test', code: 'A', rank: 42, active: true },
      { '$title': 'Ranking-Two-Test', code: 'B', rank: 42, active: true }
    ]);
    assert.equal(JSON.stringify(f.solution), before);
    assert(!JSON.stringify(result.solution).includes('expression'));
    f.expression('$title', '[DestinationOnly]');
    assert.throws(() => f.review(), /Imported row 1, column "Title".*Unknown source/);
  }
});
test('Expression errors name row and destination; explicit blanks do not bypass destination or matching-key validation', () => {
  const f = fixture('[{"Source":"A","Value":0},{"Source":"B","Value":{"nested":true}}]');
  f.expression('$title', '[Value]');
  assert.throws(() => f.review(), /Imported row 2, column "Title".*Source.*not a text value/);
  f.expression('$title', '[Missing]');
  assert.throws(() => f.review(), /Imported row 1, column "Title".*Unknown source/);
  f.expression('$title', '"Title"'); f.expression('rank', '"bad"');
  assert.throws(() => f.review(), /Imported row 1, column "Rank".*number/);
  f.expression('rank', '""');
  assert.throws(() => f.review(), /Imported row 1, column "Rank".*number/);
  Object.assign(f.mappings.find(mapping => mapping.fieldId === 'rank'), { mode: 'ignore' });
  f.expression('code', '""');
  assert.throws(() => f.review(), /key|Code|required|empty/i);
});
test('Expression choice results still require reviewed resolutions and errors remain row/column actionable', () => {
  const f = fixture('[{"Source":"A","Status":"New"},{"Source":"B","Status":"Ready"}]');
  f.expression('status', 'UPPER(LOWER([Status]))');
  const issues = data.dataImportChoiceIssues(f.source, f.mappings, f.solution, f.dataset);
  assert.deepEqual(copy(issues), [{ fieldId: 'status', value: 'NEW', rows: [1] }, { fieldId: 'status', value: 'READY', rows: [2] }]);
  assert.throws(() => f.review(), /Resolve.*Column "Status"/);
  const choices = issues.map(issue => ({ fieldId: issue.fieldId, value: issue.value, mode: 'map', target: 'Ready' }));
  assert.deepEqual(copy(f.review(false, choices).rows.map(row => row.values.status)), ['Ready', 'Ready']);
  f.expression('status', '[Unknown]');
  assert.throws(() => data.dataImportChoiceIssues(f.source, f.mappings, f.solution, f.dataset), /Imported row 1, column "Status".*Unknown/);
});
test('Expression merge preserves omitted fields and duplicate incoming keys remain blocked', () => {
  const f = fixture('[{"Source":"A"}]');
  f.dataset.rows = [{ id: 'existing', values: { code: 'A', '$title': 'Keep', rank: 5 } }];
  const result = f.review();
  assert.equal(result.solution.dataSets[0].rows[0].values.rank, 5);
  assert.equal(result.solution.dataSets[0].rows[0].values.$title, 'Keep');
  const duplicate = fixture('[{"Source":"A"},{"Source":"A"}]');
  assert.throws(() => duplicate.review(), /duplicate|unique/i);
  const blank = fixture('[{"Source":"A","Value":null}]');
  blank.expression('$title', '[Value]');
  assert.equal(blank.review().rows[0].values.$title, '');
});
test('Import dialog renders Expression mode with accessible controls, function help and independent multi-row previews', () => {
  const f = fixture('[{"Source":"A","Value":"First"},{"Source":"B"}]');
  const Dialog = load('components\\DataImportDialog').DataImportDialog;
  const button = (label, icon, action) => React.createElement('button', { type: 'button', title: label, 'aria-label': label,
    style: { display: 'inline-flex', alignItems: 'center', justifyContent: 'center' }, onClick: action }, label);
  const dialog = new Dialog({ ...f, fileName: 'Rows.json', replace: false, onImport() {}, onCancel() {}, renderButton: button });
  dialog.state.mappings = copy(f.mappings);
  Object.assign(dialog.state.mappings.find(mapping => mapping.fieldId === '$title'), { mode: 'expression', expression: '[Value]' });
  const html = server.renderToStaticMarkup(dialog.render());
  [/selected="" value="expression" aria-selected="true">Expression/, /Title - Expression/, /Insert Source Field/,
    /Insert Function/, /First/, /Missing Source Field/, /Row 2/, /aria-label="Close/, /<svg/,
    /Unused Source Columns \(Ignored\): <\/strong>None/].forEach(pattern => assert(pattern.test(html), pattern.toString()));
});
test('Expression insertion respects cursor and selection and restores keyboard focus in rendered textarea', () => {
  const document = require('../node_modules/jsdom').jsdom('<html><body><div id="root"></div></body></html>');
  const oldWindow = global.window, oldDocument = global.document, oldNavigator = global.navigator;
  global.window = document.defaultView; global.document = document;
  Object.defineProperty(global, 'navigator', { value: document.defaultView.navigator, configurable: true });
  const Editor = load('components\\ImportExpressionEditor').ImportExpressionEditor;
  let value = '"Prefix-" + "Replace" + "-End"', editor;
  function render() {
    editor = ReactDOM.render(React.createElement(Editor, { label: 'Title', source: { columns: ['Part [Code]'], rows: [{ 'Part [Code]': 'X' }], csv: false },
      expression: value, onChange(next) { value = next; render(); },
      renderButton: (label, icon, action) => React.createElement('button', { onClick: action }, label) }), document.getElementById('root'));
  }
  try {
    render(); const textarea = document.querySelector('textarea');
    textarea.setSelectionRange(12, 21);
    editor.insert('Part [Code]');
    assert.equal(value, '"Prefix-" + ["Part [Code]"] + "-End"');
    assert.equal(document.activeElement, textarea);
    assert.equal(textarea.selectionStart, 27);
    assert.equal(textarea.selectionStart, textarea.selectionEnd);
    editor.setState({ selectedFunction: 'REPLACE' });
    assert(/without regular expressions/.test(document.body.textContent));
    assert(/REPLACE\("old text", "old", "new"\)/.test(document.body.textContent));
  } finally {
    ReactDOM.unmountComponentAtNode(document.getElementById('root'));
    global.window = oldWindow; global.document = oldDocument;
    Object.defineProperty(global, 'navigator', { value: oldNavigator, configurable: true });
  }
});
};
if (require.main === module) { module.exports({ test: require('node:test') }); }

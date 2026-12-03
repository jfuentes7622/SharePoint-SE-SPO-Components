'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const engine = require('../generated-values');
const columns = ['Title', 'FirstName', 'LastName', 'PositionTitle', 'Other'].map(fieldName => ({
  fieldName, type: fieldName === 'PositionTitle' ? 'Choice' : 'Text', maxLength: 255
}));
function plan(formula, extra) { return engine.compile(columns, [{ fieldName: 'Title', formula }].concat(extra || [])); }
const person = { FirstName: 'Jose', LastName: 'Fuentes', PositionTitle: 'Senior CSA' };

test('Generated Value concatenates text and choice values and preserves literal punctuation', () => {
  assert.equal(engine.evaluate(plan("[FirstName] + ' ' + [LastName] + ' ' + [PositionTitle]"), person).Title, 'Jose Fuentes Senior CSA');
  assert.equal(engine.evaluate(plan("[LastName] + ', ' + [FirstName] + ' ' + [PositionTitle]"), person).Title, 'Fuentes, Jose Senior CSA');
  assert.equal(engine.evaluate(plan("'  ' + [firstname] + '  '"), person).Title, '  Jose  ');
});
test('Generated Value helpers handle optional, Unicode and escaped text without number coercion', () => {
  assert.equal(engine.evaluate(plan("JoinNonEmpty(' ', Trim([FirstName]), [LastName], [PositionTitle])"), {
    FirstName: ' José ', LastName: 'Fuentes', PositionTitle: null
  }).Title, 'José Fuentes');
  assert.equal(engine.evaluate(plan("Upper('Ab') + Lower('CD') + 'don''t' + \"\\\"quoted\\\"\""), {}).Title, 'ABcddon\'t"quoted"');
  assert.equal(engine.evaluate(plan("'12' + '34'"), {}).Title, '1234');
});
test('Generated Value orders dependencies and rejects self/circular references', () => {
  assert.equal(engine.evaluate(plan("[Other] + '!'", [{ fieldName: 'Other', formula: '[FirstName]' }]), person).Title, 'Jose!');
  assert.throws(() => plan('[Title]'), /Circular/);
  assert.throws(() => plan('[Other]', [{ fieldName: 'Other', formula: '[Title]' }]), /Circular/);
});
test('Generated Value rejects invalid syntax, arbitrary code and unsupported sources/destinations', () => {
  ["[FirstName] ' '", '[Missing]', 'eval("x")', 'window.alert()', '[FirstName] +', "'unterminated", 'Trim()', "Trim('a','b')", "JoinNonEmpty(' ')", '1 + 2', '[FirstName', "['FirstName']"].forEach(formula => {
    assert.throws(() => plan(formula), /Generated Value/);
  });
  ['Number', 'User', 'Lookup', 'MultiChoice', 'DateTime', 'Note', 'Calculated'].forEach(type => {
    assert.throws(() => engine.compile([{ fieldName: 'Title', type: 'Text' }, { fieldName: 'Source', type }], [{ fieldName: 'Title', formula: '[Source]' }]), /Source/);
    assert.throws(() => engine.compile([{ fieldName: 'Title', type }], [{ fieldName: 'Title', formula: "'x'" }]), /Destination/);
  });
  assert.throws(() => engine.compile([{ fieldName: 'Title', type: 'Text', readOnly: true }], [{ fieldName: 'Title', formula: "'x'" }]), /writable/);
  assert.throws(() => plan("'x'", [{ fieldName: 'title', formula: "'y'" }]), /More than one/);
});
test('Generated Value distinguishes blank from unavailable and blocks invalid lengths/required results', () => {
  assert.equal(engine.evaluate(plan('[FirstName]'), { FirstName: null }).Title, '');
  [undefined, 42, false, {}, []].forEach(value => assert.throws(() => engine.evaluate(plan('[FirstName]'), { FirstName: value }), /Source/));
  assert.throws(() => engine.evaluate(plan('[FirstName]'), {}), /not loaded/);
  assert.throws(() => engine.evaluate(plan("'" + 'x'.repeat(256) + "'"), {}), /maximum length of 255/);
  const short = engine.compile([{ fieldName: 'Title', type: 'Text', maxLength: 10 }], [{ fieldName: 'Title', formula: "'123456'", maxLength: 5 }]);
  assert.throws(() => engine.evaluate(short, {}), /maximum length of 5/);
  const required = engine.compile([{ fieldName: 'Title', type: 'Text', required: true }], [{ fieldName: 'Title', formula: "' '" }]);
  assert.throws(() => engine.evaluate(required, {}), /required/);
});
test('Generated Value bounds formula work and safely resolves prototype-like column names', () => {
  assert.throws(() => plan('('.repeat(26) + "'a'" + ')'.repeat(26)), /deeply/);
  assert.throws(() => plan("'x'".repeat(1400)), /4,096/);
  assert.throws(() => plan(Array(140).fill("'x'").join('+')), /complex/);
  const special = engine.compile([{ fieldName: 'constructor', type: 'Text' }], [{ fieldName: 'constructor', formula: "'safe'" }]);
  assert.equal(engine.evaluate(special, {}).constructor, 'safe');
});
test('Generated Value field insertion supports caret/selection and schema round trips', () => {
  assert.equal(engine.insertField('', 'FirstName'), '[FirstName]');
  assert.equal(engine.insertField('[FirstName]', 'LastName'), '[FirstName] + [LastName]');
  assert.equal(engine.insertField("JoinNonEmpty(' ', )", 'LastName', 18, 18), "JoinNonEmpty(' ', [LastName])");
  assert.deepEqual(engine.rulesFromFields(JSON.parse(JSON.stringify([{ fieldName: 'Title', generatedValue: { formula: '[FirstName]' } }]))),
    [{ fieldName: 'Title', formula: '[FirstName]', maxLength: undefined, required: false }]);
});
test('Source expressions preserve arbitrary exact names, prototype keys and quoted bracket names', () => {
  const names = ['Part [Code]', ' Name ', 'a"b\\c', 'line\nbreak', '__proto__', 'Code', 'code'];
  const values = JSON.parse(JSON.stringify(Object.fromEntries(names.map((name, index) => [name, String(index)]))));
  for (const [index, name] of names.entries()) {
    const expression = engine.insertField('', name, 0, 0, true);
    assert.equal(engine.evaluateExpression(engine.compileExpression(names, expression), values), String(index));
  }
  assert.equal(engine.evaluateExpression(engine.compileExpression(['Display Name'], '[Display Name]'), { 'Display Name': 'Ana' }), 'Ana');
  assert.throws(() => engine.compileExpression(['Code'], '[code]'), /Unknown source/);
  assert.throws(() => engine.compileExpression([], '[constructor]'), /Unknown source/);
});
test('Source expressions define blanks, scalars and unavailable or composite values without implicit object coercion', () => {
  const p = engine.compileExpression(['Value'], 'COALESCE(TRIM([Value]), "fallback")');
  for (const value of ['', ' ', null]) { assert.equal(engine.evaluateExpression(p, { Value: value }), 'fallback'); }
  assert.equal(engine.evaluateExpression(p, { Value: 0 }), '0');
  assert.equal(engine.evaluateExpression(p, { Value: false }), 'false');
  for (const value of [{}, [], Infinity, NaN, undefined]) { assert.throws(() => engine.evaluateExpression(p, { Value: value }), /Source/); }
  assert.throws(() => engine.evaluateExpression(p, {}), /not loaded/);
  assert.throws(() => engine.evaluateExpression(p, Object.create({ Value: 'inherited' })), /not loaded/);
});
test('REPLACE is literal, replaces all matches and bounds growth while COALESCE preserves selected text', () => {
  assert.equal(engine.evaluateExpression(engine.compileExpression([], 'REPLACE("a.a.", ".", "$&")'), {}), 'a$&a$&');
  assert.equal(engine.evaluateExpression(engine.compileExpression([], 'COALESCE(" ", " Keep ", "Other")'), {}), ' Keep ');
  assert.throws(() => engine.evaluateExpression(engine.compileExpression([], 'REPLACE("a", "", "x")'), {}), /nonempty/);
  const p = engine.compileExpression(['Value', 'Replacement'], 'REPLACE([Value], "a", [Replacement])');
  assert.throws(() => engine.evaluateExpression(p, { Value: 'a'.repeat(500), Replacement: 'b'.repeat(500) }), /too long/);
  for (const expression of ['REPLACE("a","b")', 'COALESCE("a")', 'window.alert("x")', 'eval("x")', '[Value].constructor']) {
    assert.throws(() => engine.compileExpression(['Value'], expression), /Generated Value/);
  }
  assert.equal(engine.evaluate(plan('REPLACE(COALESCE([FirstName], "Unknown"), "Jose", "José")'), person).Title, 'José');
});

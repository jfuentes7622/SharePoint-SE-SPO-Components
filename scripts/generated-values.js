'use strict';

function own(object, key) { return Object.prototype.hasOwnProperty.call(object, key); }
function dictionary() { return Object.create(null); }
function fail(message) { throw new Error('Generated Value: ' + message); }

function parse(formula, sourceFields) {
  if (typeof formula !== 'string' || !formula.trim()) { fail('Enter a formula.'); }
  if (formula.length > 4096) { fail('The formula exceeds 4,096 characters.'); }
  var index = 0;
  var nodes = 0;
  var references = [];
  function quoted() {
    var quote = formula.charAt(index++);
    var value = '';
    while (index < formula.length) {
      var current = formula.charAt(index++);
      if (current === quote) {
        if (formula.charAt(index) === quote) { value += quote; index += 1; continue; }
        return value;
      }
      if (current === '\\') {
        if (index >= formula.length) { fail('Unterminated quoted text.'); }
        var escaped = formula.charAt(index++);
        if (sourceFields && escaped === 'u' && /^[0-9a-f]{4}$/i.test(formula.slice(index, index + 4))) {
          value += String.fromCharCode(parseInt(formula.slice(index, index + 4), 16)); index += 4; continue;
        }
        if (sourceFields && 'nrtbf'.indexOf(escaped) >= 0) {
          value += { n: '\n', r: '\r', t: '\t', b: '\b', f: '\f' }[escaped]; continue;
        }
        if (escaped !== quote && escaped !== '\\') { fail('Only quotes and backslashes may be escaped.'); }
        value += escaped;
      } else { value += current; }
    }
    fail('Unterminated quoted text.');
  }
  function space() { while (/\s/.test(formula.charAt(index)) && index < formula.length) { index += 1; } }
  function node(value) {
    nodes += 1;
    if (nodes > 256) { fail('The formula is too complex.'); }
    return value;
  }
  function expression(depth) {
    if (depth > 24) { fail('The formula is nested too deeply.'); }
    var left = primary(depth);
    space();
    while (formula.charAt(index) === '+') {
      index += 1;
      left = node({ kind: 'concat', left: left, right: primary(depth) });
      space();
    }
    return left;
  }
  function primary(depth) {
    space();
    var character = formula.charAt(index);
    var value = '';
    if (character === "'" || character === '"') {
      return node({ kind: 'literal', value: quoted() });
    }
    if (character === '[') {
      index += 1; space();
      if (sourceFields && (formula.charAt(index) === '"' || formula.charAt(index) === "'")) {
        value = quoted(); space();
        if (formula.charAt(index++) !== ']') { fail('A field reference is missing its closing ].'); }
      } else {
        var end = formula.indexOf(']', index);
        if (end < 0) { fail('A field reference is missing its closing ].'); }
        value = formula.slice(index, end).trim();
        if (!sourceFields && !/^[A-Za-z_][A-Za-z0-9_]*$/.test(value)) { fail('Use a column internal name inside [ ].'); }
        index = end + 1;
      }
      if (!sourceFields) { value = value.toLowerCase(); }
      if (references.indexOf(value) < 0) { references.push(value); }
      return node({ kind: 'field', value: value });
    }
    if (character === '(') {
      index += 1;
      var grouped = expression(depth + 1);
      space();
      if (formula.charAt(index++) !== ')') { fail('A closing ) is required.'); }
      return grouped;
    }
    var name = /^[A-Za-z]+/.exec(formula.slice(index));
    if (name) {
      index += name[0].length;
      var functionName = name[0].toLowerCase();
      if (['joinnonempty', 'trim', 'upper', 'lower', 'replace', 'coalesce'].indexOf(functionName) < 0) { fail('Unsupported function: ' + name[0]); }
      space();
      if (formula.charAt(index++) !== '(') { fail('Expected ( after ' + name[0] + '.'); }
      var args = [expression(depth + 1)];
      space();
      while (formula.charAt(index) === ',') { index += 1; args.push(expression(depth + 1)); space(); }
      if (formula.charAt(index++) !== ')') { fail('A closing ) is required.'); }
      var valid = functionName === 'joinnonempty' || functionName === 'coalesce' ? args.length >= 2 :
        functionName === 'replace' ? args.length === 3 : args.length === 1;
      if (!valid) { fail('Incorrect argument count for ' + name[0] + '.'); }
      return node({ kind: functionName, args: args });
    }
    fail('Expected a field, quoted text or supported function near position ' + (index + 1) + '.');
  }
  var tree = expression(0);
  space();
  if (index !== formula.length) { fail('Expected + near position ' + (index + 1) + '.'); }
  return { tree: tree, references: references };
}

function rulesFromFields(fields) {
  return fields.filter(function(field) { return field && field.generatedValue !== undefined; }).map(function(field) {
    return { fieldName: field.fieldName, formula: field.generatedValue && field.generatedValue.formula,
      maxLength: field.config && field.config.maxLength, required: field.required === true };
  });
}

function compile(columns, rules) {
  var byName = dictionary();
  var byTarget = dictionary();
  var order = [];
  var sources = [];
  columns.forEach(function(column) { byName[String(column.fieldName).toLowerCase()] = column; });
  rules.forEach(function(rule) {
    var key = String(rule.fieldName || '').toLowerCase();
    var column = byName[key];
    if (!column || String(column.type).toLowerCase() !== 'text' || column.readOnly || column.hidden) {
      fail('Destination "' + rule.fieldName + '" must be a writable Single Line of Text column.');
    }
    if (own(byTarget, key)) { fail('More than one formula targets "' + column.fieldName + '".'); }
    var parsed;
    try { parsed = parse(rule.formula); } catch (error) { fail(column.fieldName + ': ' + error.message); }
    var maximum = column.maxLength > 0 ? column.maxLength : 255;
    if (rule.maxLength > 0) { maximum = Math.min(maximum, rule.maxLength); }
    byTarget[key] = { key: key, column: column, parsed: parsed, maxLength: maximum, required: column.required || rule.required };
  });
  var visiting = dictionary();
  var visited = dictionary();
  function visit(key) {
    if (visiting[key]) { fail('Circular dependency involving "' + byName[key].fieldName + '".'); }
    if (visited[key]) { return; }
    visiting[key] = true;
    var target = byTarget[key];
    target.parsed.references.forEach(function(reference) {
      var source = byName[reference];
      if (!source) { fail('Unknown source column [' + reference + '].'); }
      if (['text', 'choice'].indexOf(String(source.type).toLowerCase()) < 0) {
        fail('Source "' + source.fieldName + '" must be Single Line of Text or Choice.');
      }
      if (own(byTarget, reference)) { visit(reference); }
      else if (sources.indexOf(source.fieldName) < 0) { sources.push(source.fieldName); }
    });
    visiting[key] = false;
    visited[key] = true;
    order.push(target);
  }
  Object.keys(byTarget).forEach(visit);
  return { columns: byName, targets: order, sources: sources };
}

function evaluate(plan, values) {
  var resolved = dictionary();
  var generated = dictionary();
  Object.keys(values).forEach(function(key) { resolved[key.toLowerCase()] = values[key]; });
  plan.targets.forEach(function(target) {
    var result = readTree(target.parsed.tree, resolved, false);
    if (result.length > target.maxLength) { fail(target.column.fieldName + ' exceeds its maximum length of ' + target.maxLength + '.'); }
    if (target.required && !result.trim()) { fail(target.column.fieldName + ' is required.'); }
    resolved[target.key] = result;
    generated[target.column.fieldName] = result;
  });
  return generated;
}

function readTree(tree, resolved, scalar) {
  function read(tree) {
    var result;
    if (tree.kind === 'literal') { return tree.value; }
    if (tree.kind === 'field') {
      if (!own(resolved, tree.value) || resolved[tree.value] === undefined) { fail('Source [' + tree.value + '] was not loaded.'); }
      result = resolved[tree.value];
      if (result === null) { return ''; }
      if (scalar && (typeof result === 'boolean' || typeof result === 'number' && isFinite(result))) { result = String(result); }
      if (typeof result !== 'string') { fail('Source [' + tree.value + '] is not a text value.' +
        (scalar ? ' Use text, a finite number, boolean or null for import expressions.' : '')); }
      if (result.length > 65536) { fail('Source [' + tree.value + '] is too long.'); }
      return result;
    }
    if (tree.kind === 'concat') { result = read(tree.left) + read(tree.right); }
    else {
      var args = tree.args.map(read);
      if (tree.kind === 'trim') { result = args[0].trim(); }
      if (tree.kind === 'upper') { result = args[0].toUpperCase(); }
      if (tree.kind === 'lower') { result = args[0].toLowerCase(); }
      if (tree.kind === 'joinnonempty') { result = args.slice(1).filter(function(value) { return !!value.trim(); }).join(args[0]); }
      if (tree.kind === 'coalesce') { result = args.filter(function(value) { return !!value.trim(); })[0] || ''; }
      if (tree.kind === 'replace') {
        if (!args[1]) { fail('REPLACE requires nonempty search text.'); }
        var pieces = args[0].split(args[1]);
        if (args[0].length - (pieces.length - 1) * args[1].length + (pieces.length - 1) * args[2].length > 65536) {
          fail('The intermediate result is too long.');
        }
        result = pieces.join(args[2]);
      }
    }
    if (result.length > 65536) { fail('The intermediate result is too long.'); }
    return result;
  }
  return read(tree);
}

function compileExpression(sourceFields, formula) {
  var parsed = parse(formula, sourceFields);
  parsed.references.forEach(function(reference) {
    if (sourceFields.indexOf(reference) < 0) { fail('Unknown source field ' + JSON.stringify(reference) + '. Insert a source field from the picker.'); }
  });
  return parsed;
}

function evaluateExpression(plan, values) { return readTree(plan.tree, values, true); }

function sourceReference(fieldName) {
  return /^[A-Za-z_][A-Za-z0-9_]*$/.test(fieldName) ? '[' + fieldName + ']' : '[' + JSON.stringify(fieldName) + ']';
}

function insertField(formula, fieldName, start, end, source) {
  var position = typeof start === 'number' ? start : formula.length;
  var before = formula.slice(0, position);
  var after = formula.slice(typeof end === 'number' ? end : position);
  return before + (/[\]'")]\s*$/.test(before) ? ' + ' : '') + (source ? sourceReference(fieldName) : '[' + fieldName + ']')
    + (/^\s*[\[('"]/.test(after) ? ' + ' : '') + after;
}

exports.compile = compile;
exports.evaluate = evaluate;
exports.rulesFromFields = rulesFromFields;
exports.insertField = insertField;
exports.compileExpression = compileExpression;
exports.evaluateExpression = evaluateExpression;
exports.sourceReference = sourceReference;

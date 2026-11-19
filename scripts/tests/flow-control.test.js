'use strict';

const { test } = require('node:test');
const assert = require('node:assert/strict');
const runtime = require('../flow-control-runtime');
const events = require('../control-operation-events');

function step(id, overrides) {
  return Object.assign({
    id, name: id, operation: 'update', endpoint: 'https://example.invalid/flow',
    authentication: 'windows', enabled: true, timeoutMs: 120000, payloadJson: '{"id":"{{itemId}}"}'
  }, overrides);
}
const context = {
  operation: 'update', siteUrl: 'https://example.invalid', listName: 'Tasks', itemId: 42,
  sourceControl: 'GridControl', sourceInstanceId: 'instance', values: { Title: 'Sample' }
};

test('flow steps await true completion and pass previous output in collection order', async () => {
  const calls = [];
  let finishFirst;
  const first = new Promise(resolve => { finishFirst = resolve; });
  const run = runtime.runSequence([
    step('process'), step('email', { payloadJson: '{"result":"{{previous.result}}"}' }), step('notify')
  ], context, {
    progress() {},
    request(current, payload) {
      calls.push([current.id, payload]);
      return current.id === 'process' ? first : Promise.resolve({ status: 200, text: '{"status":"succeeded","output":{}}' });
    }
  });
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(calls.map(call => call[0]), ['process']);
  finishFirst({ status: 200, text: '{"status":"succeeded","output":{"result":"ready"}}' });
  await run;
  assert.deepEqual(calls.map(call => call[0]), ['process', 'email', 'notify']);
  assert.equal(calls[0][1].id, 42);
  assert.equal(calls[1][1].result, 'ready');
});

test('flow failures, HTTP 202, invalid responses, authentication and timeouts never run later steps', async () => {
  for (const failure of [
    { status: 202, text: '{}' }, { status: 403, text: '{}' }, { status: 200, text: 'invalid' },
    { status: 200, text: '{"status":"failed"}' }, new Error('Sign in required'), new Error('Request timed out')
  ]) {
    const calls = [];
    await assert.rejects(runtime.runSequence([step('first'), step('second')], context, {
      progress() {},
      request(current) {
        calls.push(current.id);
        return failure instanceof Error ? Promise.reject(failure) : Promise.resolve(failure);
      }
    }));
    assert.deepEqual(calls, ['first']);
  }
});

test('operation collections exclude disabled steps and other operations', async () => {
  const calls = [];
  await runtime.runSequence([step('skip', { enabled: false }), step('add', { operation: 'add' }), step('run')], context, {
    progress() {},
    request(current) { calls.push(current.id); return Promise.resolve({ status: 200, text: '{"status":"succeeded"}' }); }
  });
  assert.deepEqual(calls, ['run']);
});

test('payload substitution preserves types and rejects unavailable or prototype paths', () => {
  const payload = runtime.resolvePayload({ item: '{{itemId}}', title: 'Saved {{values.Title}}' }, context);
  assert.equal(payload.item, 42);
  assert.equal(payload.title, 'Saved Sample');
  assert.throws(() => runtime.resolvePayload('{{previous.missing}}', context), /unavailable/);
  assert.throws(() => runtime.resolvePayload('{{constructor.name}}', context), /unavailable/);
});

test('schema validation enforces required properties, types, enum and array items', () => {
  const schema = {
    type: 'object', required: ['id', 'choices'], additionalProperties: false,
    properties: { id: { type: 'integer', minimum: 1 }, choices: { type: 'array', items: { type: 'string', enum: ['yes'] } } }
  };
  runtime.validateSchema({ id: 1, choices: ['yes'] }, schema);
  for (const value of [{ id: 1 }, { id: '1', choices: [] }, { id: 0, choices: [] },
    { id: 1, choices: ['no'] }, { id: 1, choices: [], extra: true }]) {
    assert.throws(() => runtime.validateSchema(value, schema));
  }
  assert.throws(() => runtime.validateSchema({}, { $ref: 'https://example.invalid' }), /not supported/);
});

test('operation filters reject other sources, lists, instances and non-success event shapes', () => {
  const detail = Object.assign({}, context, { version: 1, eventId: 'id', waitUntil() {} });
  const filter = { sources: ['GridControl'], siteUrl: context.siteUrl, listName: 'tasks', instanceId: 'instance' };
  assert.equal(runtime.matchesOperation(detail, filter), true);
  for (const change of [{ sourceControl: 'Calendar' }, { listName: 'Other' }, { sourceInstanceId: 'other' },
    { operation: 'edit' }, { itemId: 0 }, { itemId: Infinity }, { version: 2 }, { waitUntil: undefined }]) {
    assert.equal(runtime.matchesOperation(Object.assign({}, detail, change), filter), false);
  }
});

test('completed-operation publication waits for automation and reports failures separately from saved data', async () => {
  const document = { createEvent() { return { initCustomEvent(name, bubbles, cancelable, detail) { this.type = name; this.detail = detail; } }; } };
  let detail;
  const target = { dispatchEvent(event) { detail = event.detail; event.detail.waitUntil(Promise.resolve()); } };
  const result = await events.publishOperation(target, document, context);
  assert.equal(detail.type, undefined);
  assert.equal(detail.version, 1);
  assert.ok(detail.eventId);
  assert.deepEqual(result.errors, []);
  assert.throws(() => detail.waitUntil(Promise.resolve()), /during event dispatch/);
  assert.throws(() => events.validateOperation(Object.assign({}, context, { itemId: 0 })), /requires/);
});

test('execution queues deduplicate event IDs, serialize operations and continue after a failed chain', async () => {
  const calls = [];
  const errors = [];
  const queue = runtime.createQueue(async value => {
    calls.push(value.itemId);
    if (value.itemId === 1) throw new Error('First chain failed');
  }, error => { errors.push(error.message); });
  const first = queue.enqueue('first', Object.assign({}, context, { itemId: 1 }));
  const duplicate = queue.enqueue('first', context);
  const second = queue.enqueue('second', context);
  assert.equal(first, duplicate);
  await assert.rejects(first, /First chain failed/);
  await second;
  assert.deepEqual(calls, [1, 42]);
  assert.deepEqual(errors, ['First chain failed']);
  queue.close();
  await assert.rejects(queue.enqueue('third', context), /disposed/);
});

test('invalid later configuration fails preflight before any flow is started', async () => {
  for (const invalid of [
    { timeoutMs: 0 }, { authentication: 'password' }, { payloadJson: 'invalid' },
    { schemaJson: '{"type":"object","properties":{"value":{"$ref":"remote"}}}' }
  ]) {
    let calls = 0;
    await assert.rejects(runtime.runSequence([step('first'), step('later', invalid)], context, {
      progress() {}, request() { calls++; return Promise.resolve({ status: 200, text: '{"status":"succeeded"}' }); }
    }));
    assert.equal(calls, 0);
  }
});

test('native form messages require the expected origin, frame, correlation, list and operation/item ID', () => {
  const frame = {};
  const expected = { origin: 'https://example.invalid', source: frame, correlationId: 'correlation', listName: 'Events', itemId: 42, mode: 'edit' };
  const data = { type: 'spse:native-form-operation-completed', version: 1, correlationId: 'correlation', listName: 'Events', itemId: 42, operation: 'update' };
  const event = { origin: expected.origin, source: frame, data };
  assert.equal(events.matchesNativeOperation(event, expected), true);
  assert.equal(events.matchesNativeOperation(Object.assign({}, event, { origin: 'https://other.invalid' }), expected), false);
  assert.equal(events.matchesNativeOperation(Object.assign({}, event, { source: {} }), expected), false);
  for (const change of [{ correlationId: 'old' }, { listName: 'Other' }, { itemId: 43 }, { operation: 'add' }, { version: 2 }]) {
    assert.equal(events.matchesNativeOperation(Object.assign({}, event, { data: Object.assign({}, data, change) }), expected), false);
  }
  assert.equal(events.matchesNativeOperation(Object.assign({}, event, { data: Object.assign({}, data, { operation: 'add' }) }),
    Object.assign({}, expected, { mode: 'add', itemId: 0 })), true);
});

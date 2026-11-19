'use strict';

function object(value) {
  return value !== null && typeof value === 'object' && !Array.isArray(value);
}

function createDictionary() {
  return Object.create(null);
}

function readPath(value, path) {
  return path.split('.').reduce(function (current, key) {
    if (['__proto__', 'constructor', 'prototype'].indexOf(key) >= 0 ||
        !current || !Object.prototype.hasOwnProperty.call(current, key)) {
      throw new Error('Payload placeholder is unavailable: ' + path);
    }
    return current[key];
  }, value);
}

function resolvePayload(value, context, depth) {
  depth = depth || 0;
  if (depth > 32) throw new Error('Payload nesting exceeds 32 levels.');
  if (typeof value === 'string') {
    var exact = /^\{\{([a-zA-Z0-9_.]+)\}\}$/.exec(value);
    if (exact) return readPath(context, exact[1]);
    return value.replace(/\{\{([a-zA-Z0-9_.]+)\}\}/g, function (match, path) {
      var replacement = readPath(context, path);
      if (object(replacement) || Array.isArray(replacement)) return JSON.stringify(replacement);
      return String(replacement);
    });
  }
  if (Array.isArray(value)) return value.map(function (item) { return resolvePayload(item, context, depth + 1); });
  if (object(value)) {
    var result = Object.create(null);
    Object.keys(value).forEach(function (key) {
      if (['__proto__', 'constructor', 'prototype'].indexOf(key) >= 0) throw new Error('Invalid payload property: ' + key);
      result[key] = resolvePayload(value[key], context, depth + 1);
    });
    return result;
  }
  return value;
}

function validateSchemaDefinition(schema, depth) {
  depth = depth || 0;
  if (!object(schema) || depth > 32) throw new Error('Invalid or excessively nested parameter schema.');
  if (schema.$ref || schema.pattern || schema.oneOf || schema.anyOf || schema.allOf) {
    throw new Error('Schema references, patterns and composition are not supported.');
  }
  if (schema.type !== undefined && ['object', 'array', 'string', 'boolean', 'null', 'number', 'integer'].indexOf(schema.type) < 0) {
    throw new Error('Unsupported parameter schema type.');
  }
  if (schema.required !== undefined && (!Array.isArray(schema.required) || schema.required.some(function (key) {
    return typeof key !== 'string';
  }))) throw new Error('Schema required must be an array of property names.');
  if (schema.properties !== undefined) {
    if (!object(schema.properties)) throw new Error('Schema properties must be an object.');
    Object.keys(schema.properties).forEach(function (key) {
      if (['__proto__', 'constructor', 'prototype'].indexOf(key) >= 0) throw new Error('Invalid schema property: ' + key);
      validateSchemaDefinition(schema.properties[key], depth + 1);
    });
  }
  if (schema.items) validateSchemaDefinition(schema.items, depth + 1);
}

function validateSchema(value, schema, path, depth) {
  if (depth === undefined) validateSchemaDefinition(schema);
  path = path || 'payload';
  depth = depth || 0;
  if (!object(schema) || depth > 32) throw new Error(path + ': invalid or excessively nested schema.');
  if (schema.$ref || schema.pattern || schema.oneOf || schema.anyOf || schema.allOf) {
    throw new Error(path + ': schema references, patterns and composition are not supported.');
  }
  var type = schema.type;
  var valid = type === undefined ||
    (type === 'object' && object(value)) ||
    (type === 'array' && Array.isArray(value)) ||
    (type === 'string' && typeof value === 'string') ||
    (type === 'boolean' && typeof value === 'boolean') ||
    (type === 'null' && value === null) ||
    (type === 'number' && typeof value === 'number' && isFinite(value)) ||
    (type === 'integer' && typeof value === 'number' && isFinite(value) && Math.floor(value) === value);
  if (!valid) throw new Error(path + ': expected ' + String(type) + '.');
  if (schema.enum && (!Array.isArray(schema.enum) || !schema.enum.some(function (allowed) {
    return JSON.stringify(allowed) === JSON.stringify(value);
  }))) throw new Error(path + ': value is not in the allowed choices.');
  if (typeof value === 'string') {
    if (schema.minLength !== undefined && value.length < schema.minLength) throw new Error(path + ': text is too short.');
    if (schema.maxLength !== undefined && value.length > schema.maxLength) throw new Error(path + ': text is too long.');
  }
  if (typeof value === 'number') {
    if (schema.minimum !== undefined && value < schema.minimum) throw new Error(path + ': value is below the minimum.');
    if (schema.maximum !== undefined && value > schema.maximum) throw new Error(path + ': value is above the maximum.');
  }
  if (object(value)) {
    (schema.required || []).forEach(function (key) {
      if (!Object.prototype.hasOwnProperty.call(value, key)) throw new Error(path + '.' + key + ': required value is missing.');
    });
    Object.keys(value).forEach(function (key) {
      if (schema.properties && Object.prototype.hasOwnProperty.call(schema.properties, key)) {
        validateSchema(value[key], schema.properties[key], path + '.' + key, depth + 1);
      } else if (schema.additionalProperties === false) {
        throw new Error(path + '.' + key + ': unexpected property.');
      }
    });
  }
  if (Array.isArray(value) && schema.items) {
    value.forEach(function (item, index) { validateSchema(item, schema.items, path + '[' + index + ']', depth + 1); });
  }
}

function matchesOperation(detail, filter) {
  if (!detail || detail.version !== 1 || typeof detail.eventId !== 'string' ||
      ['add', 'update', 'delete'].indexOf(detail.operation) < 0 ||
      typeof detail.itemId !== 'number' || !isFinite(detail.itemId) || detail.itemId <= 0 || Math.floor(detail.itemId) !== detail.itemId ||
      typeof detail.waitUntil !== 'function') return false;
  return (!filter.sources.length || filter.sources.indexOf(detail.sourceControl) >= 0) &&
    (!filter.instanceId || filter.instanceId === detail.sourceInstanceId) &&
    (!filter.siteUrl || filter.siteUrl.replace(/\/$/, '').toLowerCase() === String(detail.siteUrl).replace(/\/$/, '').toLowerCase()) &&
    (!filter.listName || filter.listName.toLowerCase() === String(detail.listName).toLowerCase());
}

function runSequence(steps, context, dependencies) {
  var selected = steps.filter(function (step) { return step.enabled !== false && step.operation === context.operation; });
  var previous = {};
  var outputs = [];
  var preflight = Promise.resolve().then(function () {
    var ids = [];
    selected.forEach(function (step) {
      if (!step.id || !step.name || !step.endpoint || ids.indexOf(step.id) >= 0) {
        throw new Error('Each enabled flow step requires a unique ID, name and endpoint.');
      }
      ids.push(step.id);
      if (['signedUrl', 'windows', 'entra'].indexOf(step.authentication) < 0) throw new Error(step.name + ': invalid authentication mode.');
      if (!step.timeoutMs || step.timeoutMs < 1000 || step.timeoutMs > 120000) {
        throw new Error(step.name + ': timeout must be between 1 and 120 seconds.');
      }
      JSON.parse(step.payloadJson || '{}');
      if (step.schemaJson) validateSchemaDefinition(JSON.parse(step.schemaJson));
    });
  });
  return selected.reduce(function (chain, step, index) {
    return chain.then(function () {
      dependencies.progress(step.name, index + 1, selected.length);
      var values = {};
      Object.keys(context).forEach(function (key) { values[key] = context[key]; });
      values.previous = previous;
      values.inputs = context.inputs && context.inputs[step.id] || {};
      var payload = resolvePayload(JSON.parse(step.payloadJson || '{}'), values);
      if (step.schemaJson) validateSchema(payload, JSON.parse(step.schemaJson));
      return dependencies.request(step, payload).then(function (response) {
        if (response.status === 202) throw new Error(step.name + ': HTTP 202 is acceptance, not completed execution.');
        if (response.status < 200 || response.status >= 300) throw new Error(step.name + ': HTTP ' + String(response.status) + '.');
        var body;
        try { body = JSON.parse(response.text); } catch (error) {
          throw new Error(step.name + ': the final response must be JSON with status="succeeded" and output.');
        }
        if (!object(body) || body.status !== 'succeeded') throw new Error(step.name + ': the flow did not report completed success.');
        previous = body.output === undefined ? {} : body.output;
        outputs.push(previous);
      });
    });
  }, preflight).then(function () { return outputs; });
}

function createQueue(worker, onError) {
  var tail = Promise.resolve();
  var seen = Object.create(null);
  var closed = false;
  return {
    enqueue: function (id, context) {
      if (closed) return Promise.reject(new Error('FlowControl was disposed before execution.'));
      if (Object.prototype.hasOwnProperty.call(seen, id)) return seen[id];
      var work = tail.then(function () {
        if (closed) throw new Error('FlowControl was disposed before execution.');
        return worker(context);
      });
      seen[id] = work;
      tail = work.then(function () { return undefined; }, onError);
      return work;
    },
    close: function () { closed = true; seen = Object.create(null); }
  };
}

module.exports = {
  createDictionary: createDictionary,
  resolvePayload: resolvePayload,
  validateSchema: validateSchema,
  validateSchemaDefinition: validateSchemaDefinition,
  matchesOperation: matchesOperation,
  runSequence: runSequence,
  createQueue: createQueue
};

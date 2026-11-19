'use strict';

var EVENT_NAME = 'spse:operation-completed';
var counter = 0;

function validateOperation(data) {
  if (!data || ['add', 'update', 'delete'].indexOf(data.operation) < 0 ||
      typeof data.itemId !== 'number' || !isFinite(data.itemId) || data.itemId <= 0 ||
      Math.floor(data.itemId) !== data.itemId || !data.siteUrl || !data.listName ||
      !data.sourceControl || !data.sourceInstanceId) {
    throw new Error('A completed operation requires an operation, item ID, site/list and source instance.');
  }
}

function publishOperation(target, document, data) {
  validateOperation(data);
  var promises = [];
  var accepting = true;
  var detail = {};
  Object.keys(data).forEach(function (key) { detail[key] = data[key]; });
  detail.version = 1;
  detail.eventId = data.eventId || data.sourceInstanceId + '-' + Date.now() + '-' + (++counter);
  detail.timestamp = new Date().toISOString();
  detail.waitUntil = function (promise) {
    if (!accepting || !promise || typeof promise.then !== 'function') {
      throw new Error('Operation listeners must register their completion promise during event dispatch.');
    }
    promises.push(Promise.resolve(promise).then(function () { return undefined; }, function (error) {
      var message = error && error.message ? error.message : 'Automation failed after the item operation succeeded.';
      console.error('[ControlOperationEvents] ' + message);
      return message;
    }));
  };
  var event = document.createEvent('CustomEvent');
  event.initCustomEvent(EVENT_NAME, false, false, detail);
  target.dispatchEvent(event);
  accepting = false;
  return Promise.all(promises).then(function (results) {
    return { errors: results.filter(function (message) { return message !== undefined; }) };
  });
}

function matchesNativeOperation(event, expected) {
  var data = event && event.data;
  return !!(event && expected && data && event.origin === expected.origin && event.source === expected.source &&
    data.type === 'spse:native-form-operation-completed' && data.version === 1 &&
    data.correlationId === expected.correlationId && data.listName === expected.listName &&
    typeof data.itemId === 'number' && isFinite(data.itemId) && data.itemId > 0 && Math.floor(data.itemId) === data.itemId &&
    ((expected.mode === 'add' && data.operation === 'add' && expected.itemId === 0) ||
      (expected.mode === 'edit' && ['update', 'delete'].indexOf(data.operation) >= 0 && data.itemId === expected.itemId)));
}

module.exports = {
  EVENT_NAME: EVENT_NAME, validateOperation: validateOperation, publishOperation: publishOperation,
  matchesNativeOperation: matchesNativeOperation
};

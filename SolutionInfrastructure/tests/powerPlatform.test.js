'use strict';

// Standalone focused suite: node tests\powerPlatform.test.js.
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const ts = require('typescript');
const JSZip = require('jszip');
const { DOMParser } = require('@xmldom/xmldom');
const crypto = require('crypto');
const file = path.join(__dirname, '..', 'src', 'webparts', 'solutionInfrastructure', 'powerPlatform.ts');
const result = ts.transpileModule(fs.readFileSync(file, 'utf8'), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES5 },
  fileName: file, reportDiagnostics: true
});
assert.deepStrictEqual((result.diagnostics || []).filter(item => item.category === ts.DiagnosticCategory.Error), []);
const moduleUnderTest = { exports: {} };
vm.runInNewContext(result.outputText, {
  module: moduleUnderTest, exports: moduleUnderTest.exports, require, console,
  Uint8Array, ArrayBuffer, Promise, Date, JSON, DOMParser,
  window: { crypto: { getRandomValues: bytes => crypto.randomFillSync(bytes) } }
}, { filename: file });
const api = moduleUnderTest.exports;
const tests = [];
const test = (name, execute) => tests.push({ name, execute });
const clone = value => JSON.parse(JSON.stringify(value));
const flowId = '11111111-2222-3333-4444-555555555555';
const canvasId = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
const flowFile = 'Workflows/Requests-' + flowId + '.json';
function manifest(roots = '<RootComponent type="29" id="{' + flowId + '}" />', missing = '') {
  return '<ImportExportXml><SolutionManifest><UniqueName>Research</UniqueName><LocalizedNames>' +
    '<LocalizedName description="Research Automation" languagecode="1033" /></LocalizedNames>' +
    '<Version>1.2.3.4</Version><Managed>0</Managed><RootComponents>' + roots +
    '</RootComponents><MissingDependencies>' + missing + '</MissingDependencies></SolutionManifest></ImportExportXml>';
}
async function zip(options = {}) {
  const archive = new JSZip();
  archive.file('solution.xml', options.manifest === undefined ? manifest() : options.manifest);
  if (!options.noFlow) {
    archive.file(options.flowFile || flowFile, JSON.stringify(options.flow || {
      properties: { definition: { actions: {}, triggers: {} } }
    }));
  }
  if (options.customizations) { archive.file('customizations.xml', options.customizations); }
  Object.keys(options.files || {}).forEach(name => archive.file(name, options.files[name]));
  return archive.generateAsync({
    type: 'uint8array', compression: options.compression || 'DEFLATE', streamFiles: !!options.streamFiles
  });
}
function central(bytes, filename) {
  const b = Buffer.from(bytes);
  for (let at = 0; at + 46 < b.length; at++) {
    if (b.readUInt32LE(at) === 0x02014b50 &&
        b.toString('utf8', at + 46, at + 46 + b.readUInt16LE(at + 28)) === filename) { return at; }
  }
  throw new Error('Missing fixture central entry');
}
test('native capture retains the exact ZIP bytes and inventories a GUID-backed flow without verification', async () => {
  const bytes = await zip();
  const content = await api.inspectPowerPlatformPackage(bytes);
  assert.deepStrictEqual(Buffer.from(content.bytes), Buffer.from(bytes));
  assert.notStrictEqual(content.bytes, bytes);
  assert.strictEqual(content.artifact.sha256, crypto.createHash('sha256').update(bytes).digest('hex'));
  assert.strictEqual(content.artifact.uniqueName, 'Research');
  assert.strictEqual(content.artifact.name, 'Research Automation');
  assert.strictEqual(content.artifact.managed, false);
  assert.strictEqual(content.artifact.version, '1.2.3.4');
  assert.strictEqual(content.artifact.components[0].id, flowId);
  assert.strictEqual(content.artifact.components[0].kind, 'flow');
  assert(content.artifact.dependencies.every(dep => dep.verified === false));
  api.verifyPowerPlatformContent(content);
  bytes[0] = 0;
  assert.strictEqual(content.bytes[0], 0x50);
});
test('recapture preserves logical identity with an immutable new content identity, stable dependency IDs and incremented revision', async () => {
  const bytes = await zip();
  const first = await api.inspectPowerPlatformPackage(bytes);
  const before = JSON.stringify(first.artifact);
  const second = await api.inspectPowerPlatformPackage(bytes, first.artifact);
  assert.strictEqual(second.artifact.id, first.artifact.id);
  assert.notStrictEqual(second.artifact.contentId, first.artifact.contentId);
  assert.strictEqual(second.artifact.revision, 2);
  assert.strictEqual(second.artifact.sha256, first.artifact.sha256);
  assert.strictEqual(JSON.stringify(first.artifact), before);
  assert.strictEqual(second.artifact.dependencies[0].id, first.artifact.dependencies[0].id);
  await assert.rejects(api.inspectPowerPlatformPackage(await zip({
    manifest: manifest().replace('Research</UniqueName>', 'Other</UniqueName>')
  }), first.artifact), /identity/);
});
test('inventory records SharePoint sites/lists, URLs, environment/connection references and external flow dependencies with property evidence', async () => {
  const content = await api.inspectPowerPlatformPackage(await zip({
    flow: {
      properties: {
        connectionReferences: { sharepoint: { connectionName: 'shared_sharepointonline' } },
        definition: { actions: {
          GetRows: { inputs: { host: { apiId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline' },
            parameters: { dataset: 'https://farm.example/sites/research', table: canvasId } } },
          Child: { type: 'Workflow', inputs: { host: { workflowReferenceName: canvasId } } },
          Dataverse: { inputs: { host: { apiId: '/providers/Microsoft.PowerApps/apis/shared_commondataserviceforapps' } } },
          Variable: { inputs: "@parameters('Research_Site')" }
        } }
      }
    },
    customizations: '<ImportExportXml><connectionreferences><connectionreference connectionreferencelogicalname="Research_SP" /></connectionreferences>' +
      '<environmentvariabledefinitions><environmentvariabledefinition schemaname="Research_Site">' +
      '<defaultvalue>https://farm.example/sites/research</defaultvalue></environmentvariabledefinition></environmentvariabledefinitions></ImportExportXml>'
  }));
  const dependencies = content.artifact.dependencies;
  ['sharepoint-site', 'sharepoint-list', 'hardcoded-url', 'connection-reference', 'environment-variable',
    'child-flow', 'unsupported-dataverse'].forEach(kind => assert(dependencies.some(dep => dep.kind === kind), kind));
  const site = dependencies.find(dep => dep.kind === 'sharepoint-site');
  assert.strictEqual(site.reference, 'https://farm.example/sites/research');
  assert.strictEqual(site.handling, 'map');
  assert(site.evidence.includes(flowFile + ':$.properties.definition.actions.GetRows.inputs.parameters.dataset'));
  assert(dependencies.every(dep => dep.evidence && !dep.verified));
  api.validatePowerPlatform([content.artifact], []);
});
test('canvas is opaque and Dataverse/model-driven/custom forms and missing dependencies remain explicit blockers', async () => {
  const roots = '<RootComponent type="300" id="' + canvasId + '"/><RootComponent type="1" schemaName="account"/>' +
    '<RootComponent type="80" id="' + flowId + '"/><RootComponent type="380" schemaName="Research_Site"/>';
  const content = await api.inspectPowerPlatformPackage(await zip({
    noFlow: true, manifest: manifest(roots, '<MissingDependency><Required schemaName="ExternalConnection" /></MissingDependency>'),
    files: { ['CanvasApps/App-' + canvasId + '.msapp']: Buffer.from([1, 2, 3]) },
    customizations: '<ImportExportXml><Entities><Entity Name="account" /></Entities><AppModule Id="' + flowId + '"/><SystemForm /></ImportExportXml>'
  }));
  assert(content.artifact.components.some(item => item.kind === 'canvas'));
  ['opaque-canvas-not-verified', 'unsupported-native-component', 'missing-native-dependency',
    'unsupported-dataverse', 'unsupported-model-driven', 'environment-variable'].forEach(kind =>
    assert(content.artifact.dependencies.some(dep => dep.kind === kind), kind));
  const changed = clone(content.artifact);
  const opaque = changed.dependencies.find(dep => dep.kind === 'opaque-canvas-not-verified');
  opaque.handling = 'include'; opaque.verified = true;
  assert.throws(() => api.validatePowerPlatform([changed], []), /verification/);
});
test('native XML supplies GUID identity for filenames without GUIDs, including named canvas roots', async () => {
  const content = await api.inspectPowerPlatformPackage(await zip({
    flowFile: 'Workflows/Requests.json',
    manifest: manifest('<RootComponent type="29" id="' + flowId + '"/><RootComponent type="300" schemaName="Research_App"/>'),
    files: { 'CanvasApps/Research_App_DocumentUri.msapp': Buffer.from([1, 2, 3]) },
    customizations: '<ImportExportXml><Workflows><Workflow WorkflowId="{' + flowId + '}">' +
      '<JsonFileName>/Workflows/Requests.json</JsonFileName></Workflow></Workflows>' +
      '<CanvasApps><CanvasApp Name="Research_App"><CanvasAppId>' + canvasId + '</CanvasAppId>' +
      '<DocumentUri>/CanvasApps/Research_App_DocumentUri.msapp</DocumentUri></CanvasApp></CanvasApps></ImportExportXml>'
  }));
  assert(content.artifact.components.some(item => item.id === flowId && item.kind === 'flow'));
  assert(content.artifact.components.some(item => item.id === canvasId && item.kind === 'canvas'));
  const changed = await api.inspectPowerPlatformPackage(await zip({
    files: { ['CanvasApps/App-' + canvasId + '.msapp']: Buffer.from([1]) },
    manifest: manifest('<RootComponent type="29" id="' + flowId + '"/><RootComponent type="300" id="' + canvasId + '"/>')
  }));
  const firstFlow = content.artifact.dependencies.find(dep => dep.kind === 'flow-inspection-not-verified');
  const secondFlow = changed.artifact.dependencies.find(dep => dep.kind === 'flow-inspection-not-verified');
  assert.notStrictEqual(firstFlow.id, secondFlow.id, 'Evidence is part of deterministic identity');
});
test('strict validation rejects identity collisions, unknown properties, invalid mappings and forged unsupported verification', async () => {
  const content = await api.inspectPowerPlatformPackage(await zip({
    flow: { inputs: { parameters: { table: flowId } } }
  }));
  const original = content.artifact;
  assert.throws(() => api.validatePowerPlatform([original, original], []), /Duplicate/);
  const mapped = clone(original);
  const dependency = mapped.dependencies.find(dep => dep.kind === 'sharepoint-list');
  dependency.resourceId = 'requests'; dependency.verified = true;
  assert.throws(() => api.validatePowerPlatform([mapped], []), /dependency/);
  api.validatePowerPlatform([mapped], ['requests']);
  delete dependency.resourceId;
  assert.throws(() => api.validatePowerPlatform([mapped], []), /verification/);
  for (const change of [
    a => { a.unknown = true; }, a => { a.revision = 0; }, a => { a.sha256 = 123; },
    a => { a.managed = 'false'; }, a => { a.components.push(a.components[0]); },
    a => { a.dependencies.push(a.dependencies[0]); }, a => { a.capturedAt = '2026-02-31T00:00:00.000Z'; }
  ]) {
    const invalid = clone(original); change(invalid);
    assert.throws(() => api.validatePowerPlatform([invalid], []), /Power Platform/);
  }
  assert.throws(() => api.validatePowerPlatform(Array(21).fill(original), []), /inventory/);
});
test('content integrity rejects byte/hash/size tampering', async () => {
  const content = await api.inspectPowerPlatformPackage(await zip());
  const changed = { artifact: clone(content.artifact), bytes: new Uint8Array(content.bytes) };
  changed.bytes[50] ^= 1;
  assert.throws(() => api.verifyPowerPlatformContent(changed), /integrity/);
  changed.bytes = content.bytes; changed.artifact.sha256 = '0'.repeat(64);
  assert.throws(() => api.verifyPowerPlatformContent(changed), /integrity/);
  changed.artifact = clone(content.artifact); changed.artifact.size--;
  assert.throws(() => api.verifyPowerPlatformContent(changed), /integrity/);
});
test('optional inert source provenance is bounded and portable but never inherited on recapture', async () => {
  const content = await api.inspectPowerPlatformPackage(await zip());
  content.artifact.source = { tenantId: flowId, environmentId: 'Default-' + canvasId, cloud: 'Public', label: 'Authoring Environment' };
  api.validatePowerPlatform([content.artifact], []);
  api.verifyPowerPlatformContent(content);
  const recaptured = await api.inspectPowerPlatformPackage(content.bytes, content.artifact);
  assert.strictEqual(recaptured.artifact.source, undefined);
  for (const change of [
    source => { source.label = 'https://environment.example'; },
    source => { source.label = 'password=private-test-literal'; },
    source => { source.cloud = 'https://environment.example'; },
    source => { source.tenantId = 'user@example.test'; },
    source => { source.environmentId = 'x'.repeat(161); },
    source => { source.label = ''; },
    source => { source.endpoint = 'https://environment.example'; }
  ]) {
    const artifact = clone(content.artifact); change(artifact.source);
    assert.throws(() => api.validatePowerPlatform([artifact], []), /Power Platform/);
  }
});
test('ZIP preflight rejects malformed, oversized, encrypted, traversal, duplicate and unsupported archive entries', async () => {
  await assert.rejects(api.inspectPowerPlatformPackage(new Uint8Array(30)), /ZIP/);
  await assert.rejects(api.inspectPowerPlatformPackage(new Uint8Array(api.maxPowerPlatformBytes + 1)), /oversized/);
  await assert.rejects(api.inspectPowerPlatformPackage(await zip({ files: { '../escape.json': '{}' } })), /path/);
  await assert.rejects(api.inspectPowerPlatformPackage(await zip({ files: { 'NUL.json': '{}' } })), /path/);
  await assert.rejects(api.inspectPowerPlatformPackage(await zip({ files: { 'Solution.xml': '<x/>' } })), /Duplicate/);
  const base = await zip({ compression: 'STORE' });
  for (const alter of [
    (b, at) => b.writeUInt16LE(1, at + 8),
    (b, at) => b.writeUInt16LE(99, at + 10),
    (b, at) => b.writeUInt32LE(api.maxPowerPlatformBytes + 1, at + 24),
    (b, at) => b.writeUInt32LE(0xa0000000, at + 38)
  ]) {
    const bytes = Buffer.from(base), at = central(bytes, 'solution.xml'); alter(bytes, at);
    await assert.rejects(api.inspectPowerPlatformPackage(new Uint8Array(bytes)), /ZIP/);
  }
  const count = Buffer.from(base); count.writeUInt16LE(1001, count.length - 12); count.writeUInt16LE(1001, count.length - 14);
  await assert.rejects(api.inspectPowerPlatformPackage(new Uint8Array(count)), /limits/);
});
test('DEFLATE guard rejects lying expanded sizes before JSZip and validates stored, deflated and descriptor archives', async () => {
  const bytes = Buffer.from(await zip({ files: { 'payload.bin': 'A'.repeat(250000) } }));
  const at = central(bytes, 'payload.bin'), local = bytes.readUInt32LE(at + 42);
  bytes.writeUInt32LE(1, at + 24); bytes.writeUInt32LE(1, local + 22);
  await assert.rejects(api.inspectPowerPlatformPackage(new Uint8Array(bytes)), /size|expansion/);
  for (const options of [{ compression: 'STORE' }, { streamFiles: true }, { files: { 'payload.bin': 'A'.repeat(250000) } }]) {
    const content = await api.inspectPowerPlatformPackage(await zip(options));
    api.verifyPowerPlatformContent(content);
  }
  const corrupt = Buffer.from(await zip({ compression: 'STORE' }));
  const directory = central(corrupt, flowFile), offset = corrupt.readUInt32LE(directory + 42);
  corrupt[offset + 30 + corrupt.readUInt16LE(offset + 26) + corrupt.readUInt16LE(offset + 28)] ^= 1;
  await assert.rejects(api.inspectPowerPlatformPackage(new Uint8Array(corrupt)), /CRC/);
});
test('native XML and JSON reject DTD/entities, malformed content, missing support, ambiguous GUIDs and secrets without echoing them', async () => {
  const cases = [
    { manifest: '<!DOCTYPE x [<!ENTITY x SYSTEM "file:///C:/private">]>' + manifest() },
    { manifest: '<ImportExportXml><SolutionManifest></ImportExportXml>' },
    { manifest: manifest().replace('<Managed>0</Managed>', '<Managed>false</Managed>') },
    { manifest: manifest('<RootComponent type="1" schemaName="account"/>'), noFlow: true },
    { flowFile: 'Workflows/not-a-guid.json' },
    { flowFile: 'Workflows/' + canvasId + '.json' },
    { flow: { password: 'private-test-literal' } },
    { files: { [flowFile]: '{"\\u0070assword":"private-test-literal"}' } },
    { flow: { url: 'https://example.test/trigger?api-version=1&sig=private-test-literal' } },
    { flow: { url: 'https://example.test/trigger?%73%69%67=private-test-literal' } },
    { files: { 'extra.json': '{"password":"private-test-literal"}' } },
    { customizations: '<ImportExportXml password="private-test-literal"/>' },
    { files: { 'bad.json': '{' } },
    { files: { 'large.json': '"' + 'x'.repeat(2 * 1024 * 1024) + '"' } }
  ];
  for (const options of cases) {
    await assert.rejects(api.inspectPowerPlatformPackage(await zip(options)), error =>
      !error.message.includes('private-test-literal'));
  }
});
test('bounded inspection rejects excessively deep flow JSON and total ZIP expansion over 60 MB', async () => {
  let deep = {};
  for (let i = 0; i < 45; i++) { deep = { nested: deep }; }
  await assert.rejects(api.inspectPowerPlatformPackage(await zip({ flow: deep })), /inspection limit/);
  const payload = 'A'.repeat(16 * 1024 * 1024);
  await assert.rejects(api.inspectPowerPlatformPackage(await zip({
    files: { 'one.bin': payload, 'two.bin': payload, 'three.bin': payload, 'four.bin': payload }
  })), /oversized ZIP entry/);
});

(async () => {
  for (const entry of tests) {
    await entry.execute();
    console.log('PASS ' + entry.name);
  }
  console.log(tests.length + ' Power Platform tests passed.');
})().catch(error => { console.error(error); process.exitCode = 1; });

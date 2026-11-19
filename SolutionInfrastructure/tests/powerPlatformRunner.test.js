'use strict';

// Standalone, dependency-free suite. PAC is always a local fake, never the CLI.
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const cp = require('child_process');
const script = path.join(__dirname, '..', 'scripts', 'power-platform.ps1');
const workspace = fs.mkdtempSync(path.join(__dirname, '.power-platform-runner-'));
const fake = path.join(workspace, 'pac.ps1');
const calls = path.join(workspace, 'calls.json');
const sha = bytes => crypto.createHash('sha256').update(bytes).digest('hex');
let passed = 0;
const guid = '11111111-2222-3333-4444-555555555555';
const xml = '<ImportExportXml><SolutionManifest><UniqueName>Research</UniqueName>' +
  '<Version>1.2.3.4</Version><Managed>0</Managed></SolutionManifest></ImportExportXml>';

function crc32(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) { crc = (crc >>> 1) ^ ((crc & 1) ? 0xedb88320 : 0); }
  }
  return (crc ^ 0xffffffff) >>> 0;
}
function zip(entries) {
  const local = [], central = [];
  let offset = 0;
  Object.keys(entries).forEach(name => {
    const filename = Buffer.from(name), bytes = Buffer.from(entries[name]);
    const header = Buffer.alloc(30), directory = Buffer.alloc(46), crc = crc32(bytes);
    header.writeUInt32LE(0x04034b50, 0); header.writeUInt16LE(20, 4);
    header.writeUInt32LE(crc, 14); header.writeUInt32LE(bytes.length, 18);
    header.writeUInt32LE(bytes.length, 22); header.writeUInt16LE(filename.length, 26);
    directory.writeUInt32LE(0x02014b50, 0); directory.writeUInt16LE(20, 4); directory.writeUInt16LE(20, 6);
    directory.writeUInt32LE(crc, 16); directory.writeUInt32LE(bytes.length, 20);
    directory.writeUInt32LE(bytes.length, 24); directory.writeUInt16LE(filename.length, 28);
    directory.writeUInt32LE(offset, 42);
    local.push(header, filename, bytes); central.push(directory, filename);
    offset += header.length + filename.length + bytes.length;
  });
  const directory = Buffer.concat(central), end = Buffer.alloc(22), count = Object.keys(entries).length;
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(count, 8); end.writeUInt16LE(count, 10);
  end.writeUInt32LE(directory.length, 12); end.writeUInt32LE(offset, 16);
  return Buffer.concat(local.concat([directory, end]));
}
function fingerprint(m) {
  return sha([m.solutionId, m.releaseId, m.artifactId, m.sha256, m.settingsSha256,
    m.environment.id, m.environment.tenantId, m.environment.environmentId, m.environment.dataverseUrl,
    m.sharePoint.id, m.sharePoint.destination.url].join('\n'));
}
function save(bundle) {
  bundle.manifest.fingerprint = fingerprint(bundle.manifest);
  fs.writeFileSync(path.join(bundle.folder, 'deployment.json'), JSON.stringify(bundle.manifest));
}
function bundle() {
  const folder = fs.mkdtempSync(path.join(workspace, 'bundle-'));
  const bytes = zip({ 'solution.xml': xml, ['Workflows/Requests-' + guid + '.json']: '{"properties":{"definition":{}}}' });
  const settings = { EnvironmentVariables: [{ SchemaName: 'Research_Site', Value: 'https://farm.example/sites/research' }],
    ConnectionReferences: [{ LogicalName: 'Research_SP', ConnectionId: 'shared-sharepointonline-id',
      ConnectorId: '/providers/Microsoft.PowerApps/apis/shared_sharepointonline' }] };
  const settingsBytes = JSON.stringify(settings);
  fs.writeFileSync(path.join(folder, 'solution.zip'), bytes);
  fs.writeFileSync(path.join(folder, 'deployment-settings.json'), settingsBytes);
  const manifest = { formatVersion: 1, solutionId: 'solution-id', releaseId: 'release-id', artifactId: 'artifact-id',
    sha256: sha(bytes), settingsSha256: sha(settingsBytes), packageFile: 'solution.zip',
    settingsFile: 'deployment-settings.json',
    environment: { id: 'a'.repeat(32), label: 'Test Org', tenantId: guid, environmentId: guid,
      cloud: 'Public', dataverseUrl: 'https://org.crm.dynamics.com', environment: 'Test' },
    sharePoint: { id: 'destination-id', solutionId: 'solution-id', label: 'Research', environment: 'Test',
      storage: { url: 'https://farm.example/sites/registry', siteId: guid, webId: guid },
      destination: { url: 'https://farm.example/sites/research', siteId: guid, webId: guid },
      registry: 'SPS-SolutionInfrastructure/Definitions' }, fingerprint: '' };
  const result = { folder, manifest, settings };
  save(result);
  return result;
}
function run(args, extraEnvironment) {
  if (fs.existsSync(calls)) { fs.unlinkSync(calls); }
  // Resolve only the fake PAC even if a real PAC is installed on the machine.
  const harness = '$env:PATH = $env:PP_FAKE_DIR; & $env:PP_RUNNER @args';
  return cp.spawnSync('pwsh', ['-NoLogo', '-NoProfile', '-NonInteractive', '-Command', harness].concat(args), {
    encoding: 'utf8', env: Object.assign({}, process.env, { PP_FAKE_DIR: workspace, PP_CALLS: calls,
      PP_RUNNER: script, PP_EXIT: '0' }, extraEnvironment || {}), timeout: 30000
  });
}
function deploy(b, changes, extraEnvironment) {
  const args = ['-Action', 'Deploy', '-BundlePath', b.folder, '-ConfirmEnvironment',
    b.manifest.environment.tenantId + '/' + b.manifest.environment.environmentId,
    '-ConfirmSolution', b.manifest.solutionId + '/' + b.manifest.releaseId, '-ApproveActivationRisk'];
  return run(changes ? changes(args) : args, extraEnvironment);
}
function receipts(b) {
  return fs.readdirSync(b.folder).filter(name => /^deployment-result-.*\.json$/.test(name))
    .map(name => JSON.parse(fs.readFileSync(path.join(b.folder, name), 'utf8')));
}
function rejected(b, result) {
  assert.notStrictEqual(result.status, 0, result.stdout + result.stderr);
  assert.strictEqual(fs.existsSync(calls), false, 'PAC must not run after failed preflight');
  const receipt = receipts(b).pop();
  assert(receipt, result.stdout + result.stderr);
  assert.strictEqual(receipt.status, 'PreflightFailed');
  assert.strictEqual(receipt.exitCode, null);
  assert.strictEqual(typeof receipt.error, 'string');
}
function test(name, execute) {
  execute(); passed++; console.log('PASS ' + name);
}

fs.writeFileSync(fake, [
  '[IO.File]::WriteAllText($env:PP_CALLS, (ConvertTo-Json -InputObject @($args) -Compress))',
  'if ($args[1] -eq "export") {',
  '  $at = [Array]::IndexOf($args, "--path")',
  '  [IO.File]::Copy($env:PP_EXPORT, $args[$at + 1])',
  '}',
  'Write-Output "native diagnostic"',
  'Write-Output "access_token=private-test-literal"',
  'exit ([int]$env:PP_EXIT)'
].join('\n'));

try {
  test('valid import uses only explicit target, native package and canonical settings; receipt is not runtime verification', () => {
    const b = bundle(), before = fs.readFileSync(path.join(b.folder, 'solution.zip'));
    const result = deploy(b);
    assert.strictEqual(result.status, 0, result.stdout + result.stderr);
    assert.deepStrictEqual(JSON.parse(fs.readFileSync(calls, 'utf8')), ['solution', 'import', '--environment',
      b.manifest.environment.dataverseUrl, '--path', path.join(b.folder, 'solution.zip'),
      '--settings-file', path.join(b.folder, 'deployment-settings.json')]);
    assert.deepStrictEqual(fs.readFileSync(path.join(b.folder, 'solution.zip')), before);
    const receipt = receipts(b)[0];
    assert.strictEqual(receipt.status, 'ImportSucceeded'); assert.strictEqual(receipt.exitCode, 0);
    assert.strictEqual(receipt.error, '');
    assert.strictEqual(receipt.runtimeVerified, false); assert.strictEqual(receipt.fingerprint, b.manifest.fingerprint);
    assert.deepStrictEqual(receipt.environment, b.manifest.environment);
    assert(receipt.started && receipt.finished);
    const output = fs.readFileSync(path.join(b.folder, receipt.logFile), 'utf8');
    assert(output.includes('native diagnostic')); assert(!output.includes('private-test-literal'));
  });
  test('package, settings and fingerprint tampering are blocked without PAC execution', () => {
    for (const change of [
      b => { b.manifest.sha256 = '0'.repeat(64); save(b); },
      b => { fs.appendFileSync(path.join(b.folder, 'deployment-settings.json'), ' '); },
      b => { b.manifest.fingerprint = '0'.repeat(64); fs.writeFileSync(path.join(b.folder, 'deployment.json'), JSON.stringify(b.manifest)); }
    ]) {
      const b = bundle(); change(b); rejected(b, deploy(b));
    }
  });
  test('both exact identity confirmations and activation acknowledgment are mandatory', () => {
    for (const flag of ['-ConfirmEnvironment', '-ConfirmSolution', '-ApproveActivationRisk']) {
      const b = bundle();
      rejected(b, deploy(b, args => {
        const index = args.indexOf(flag); args.splice(index, flag === '-ApproveActivationRisk' ? 1 : 2); return args;
      }));
    }
    const b = bundle();
    rejected(b, deploy(b, args => { args[args.indexOf('-ConfirmEnvironment') + 1] = 'WRONG'; return args; }));
  });
  test('unknown fields, unsafe paths/URLs/GUIDs, duplicate mappings and credential-like settings are rejected', () => {
    for (const change of [
      b => { b.manifest.unknown = 'x'; },
      b => { b.manifest.packageFile = '..\\solution.zip'; },
      b => { b.manifest.environment.dataverseUrl = 'https://user:password@org.example'; },
      b => { b.manifest.environment.dataverseUrl = 'https://org.example/path'; },
      b => { b.manifest.environment.tenantId = 'invalid'; },
      b => { b.settings.EnvironmentVariables.push(b.settings.EnvironmentVariables[0]); },
      b => { b.settings.ConnectionReferences.push(b.settings.ConnectionReferences[0]); },
      b => { b.settings.EnvironmentVariables[0].Value = 'https://example.test?sig=private-test-literal'; },
      b => { b.settings.EnvironmentVariables[0].SchemaName = 'Research_ClientSecret'; }
    ]) {
      const b = bundle(); change(b);
      const bytes = JSON.stringify(b.settings);
      fs.writeFileSync(path.join(b.folder, 'deployment-settings.json'), bytes);
      b.manifest.settingsSha256 = sha(bytes); save(b);
      const result = deploy(b); rejected(b, result);
      assert(!(result.stdout + result.stderr).includes('private-test-literal'));
    }
  });
  test('duplicate JSON keys, malformed/DTD XML, missing supported content and malformed native identities are rejected', () => {
    const duplicate = bundle();
    fs.writeFileSync(path.join(duplicate.folder, 'deployment.json'),
      JSON.stringify(duplicate.manifest).replace('"formatVersion":1', '"formatVersion":1,"formatVersion":1'));
    rejected(duplicate, deploy(duplicate));
    for (const entries of [
      { 'solution.xml': '<!DOCTYPE x [<!ENTITY x SYSTEM "file:///C:/private">]>' + xml, 'Workflows/test.json': '{}' },
      { 'solution.xml': '<ImportExportXml>', 'Workflows/test.json': '{}' },
      { 'solution.xml': xml },
      { 'solution.xml': xml.replace('<Managed>0</Managed>', '<Managed>false</Managed>'), 'Workflows/test.json': '{}' },
      { 'solution.xml': xml, '../escape.json': '{}', 'Workflows/test.json': '{}' }
    ]) {
      const b = bundle(), bytes = zip(entries);
      fs.writeFileSync(path.join(b.folder, 'solution.zip'), bytes);
      b.manifest.sha256 = sha(bytes); save(b); rejected(b, deploy(b));
    }
  });
  test('PAC failure records one failed import and warns to inspect native history without retry', () => {
    const b = bundle(), result = deploy(b, null, { PP_EXIT: '17' });
    assert.notStrictEqual(result.status, 0);
    assert(fs.existsSync(calls));
    const receipt = receipts(b)[0];
    assert.strictEqual(receipt.status, 'ImportFailed'); assert.strictEqual(receipt.exitCode, 17);
    assert(/native import history/i.test(receipt.error));
    assert(/native import history/i.test(result.stderr));
    assert.strictEqual(receipts(b).length, 1);
    assert.strictEqual(receipt.runtimeVerified, false);
  });
  test('missing PAC is a preflight failure, and capture refuses existing output before cloud execution', () => {
    const b = bundle();
    const fakePath = path.join(workspace, 'pac-disabled.ps1');
    fs.renameSync(fake, fakePath);
    try { rejected(b, deploy(b)); } finally { fs.renameSync(fakePath, fake); }
    const existing = path.join(workspace, 'existing'); fs.mkdirSync(existing);
    const result = run(['-Action', 'Capture', '-EnvironmentUrl', 'https://org.crm.dynamics.com',
      '-SolutionName', 'Research', '-OutputPath', existing]);
    assert.notStrictEqual(result.status, 0); assert.strictEqual(fs.existsSync(calls), false);
  });
  test('capture exports the published authoring snapshot unchanged with explicit target and no overwrite/publish', () => {
    const b = bundle(), output = path.join(workspace, 'capture');
    const result = run(['-Action', 'Capture', '-EnvironmentUrl', 'https://org.crm.dynamics.com',
      '-SolutionName', 'Research', '-OutputPath', output], { PP_EXPORT: path.join(b.folder, 'solution.zip') });
    assert.strictEqual(result.status, 0, result.stdout + result.stderr);
    assert.deepStrictEqual(JSON.parse(fs.readFileSync(calls, 'utf8')), ['solution', 'export', '--environment',
      'https://org.crm.dynamics.com', '--name', 'Research', '--path', path.join(output, 'solution.zip')]);
    assert.deepStrictEqual(fs.readFileSync(path.join(output, 'solution.zip')), fs.readFileSync(path.join(b.folder, 'solution.zip')));
    assert(/published authoring snapshot/i.test(result.stdout));
  });
  console.log(passed + ' Power Platform runner tests passed.');
} finally {
  // Node 10 is used by this legacy component; avoid fs.rmSync.
  function remove(folder) {
    fs.readdirSync(folder).forEach(name => {
      const file = path.join(folder, name);
      if (fs.lstatSync(file).isDirectory()) { remove(file); } else { fs.unlinkSync(file); }
    });
    fs.rmdirSync(folder);
  }
  remove(workspace);
}

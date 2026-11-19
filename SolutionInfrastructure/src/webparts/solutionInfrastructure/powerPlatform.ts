import * as JSZip from 'jszip';
import { sha256 } from 'js-sha256';

export interface PowerPlatformComponent { id: string; name: string; kind: 'flow' | 'canvas' | 'unsupported'; }
export interface PowerPlatformDependency {
  id: string; kind: string; reference: string; evidence: string;
  handling: 'map' | 'external' | 'include' | 'exclude'; resourceId?: string; verified: boolean;
}
export interface PowerPlatformArtifact {
  id: string; contentId: string; revision: number; name: string; uniqueName: string; version: string;
  managed: boolean; size: number; sha256: string; capturedAt: string;
  components: PowerPlatformComponent[]; dependencies: PowerPlatformDependency[];
  source?: { tenantId: string; environmentId: string; cloud: string; label: string };
}
export interface PowerPlatformContent { artifact: PowerPlatformArtifact; bytes: Uint8Array; }

export const maxPowerPlatformBytes = 20 * 1024 * 1024;
export const maxPowerPlatformArtifacts = 20;
const maxExpanded = 60 * 1024 * 1024;
const maxText = 2 * 1024 * 1024;
const guidPattern = /[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/ig;
interface JsonObject { [key: string]: JsonValue; }
interface JsonArray extends Array<JsonValue> {}
type JsonValue = string | number | boolean | JsonObject | JsonArray;

function fail(message: string): never { throw new Error('Power Platform: ' + message); }
function text(value: string, max: number = 2048): boolean {
  return typeof value === 'string' && value.length > 0 && value.length <= max && !/[\u0000-\u001f]/.test(value);
}
function keys(value: Object, required: string[], optional: string[] = []): void {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
      Object.keys(value).some(key => required.indexOf(key) < 0 && optional.indexOf(key) < 0) ||
      required.some(key => !Object.prototype.hasOwnProperty.call(value, key))) { fail('Invalid metadata shape.'); }
}
function integer(value: number, min: number, max: number): boolean {
  return typeof value === 'number' && isFinite(value) && Math.floor(value) === value && value >= min && value <= max;
}
function identity(value: string): boolean { return text(value, 160) && /^[a-z0-9_.:-]+$/i.test(value); }
function unique(value: string, seen: { [key: string]: boolean }): void {
  const key = '$' + value.toLowerCase();
  if (seen[key]) { fail('Duplicate identity.'); }
  seen[key] = true;
}
function sensitive(value: string): boolean {
  let decoded = value;
  for (let i = 0; i < 2 && /%[0-9a-f]{2}/i.test(decoded); i++) {
    try { decoded = decodeURIComponent(decoded); } catch (error) { break; }
  }
  value += '\n' + decoded;
  return /(?:[?&](?:sig|signature|token|access_token|code|client_secret|password|sv|se|sp)=)|(?:\bBearer\s+[a-z0-9._-]+)|(?:-----BEGIN [^-]*PRIVATE KEY)/i.test(value) ||
    /"(?:password|passwd|client_secret|clientsecret|access_token|refresh_token|accountkey|sharedaccesskey|authorization)"\s*:\s*"(?!\s*(?:"|@|\$\{))[^"]+"/i.test(value) ||
    /<(?:password|client_secret|clientsecret|access_token|refresh_token|accountkey|sharedaccesskey|authorization)(?:\s[^>]*)?>\s*[^<\s][^<]*</i.test(value) ||
    /\b(?:password|client_secret|clientsecret|access_token|refresh_token|accountkey|sharedaccesskey|authorization)\s*=\s*["'][^"']+["']/i.test(value);
}

export function validatePowerPlatform(artifacts: PowerPlatformArtifact[], resourceIds: string[]): void {
  if (!Array.isArray(artifacts) || artifacts.length > maxPowerPlatformArtifacts || !Array.isArray(resourceIds) ||
      resourceIds.some(id => !identity(id))) { fail('Invalid artifact inventory.'); }
  const ids: { [key: string]: boolean } = {};
  const contentIds: { [key: string]: boolean } = {};
  let inventory = 0;
  artifacts.forEach(artifact => {
    keys(artifact, ['id', 'contentId', 'revision', 'name', 'uniqueName', 'version', 'managed', 'size', 'sha256', 'capturedAt', 'components', 'dependencies'], ['source']);
    if (!identity(artifact.id) || !identity(artifact.contentId) || artifact.id === artifact.contentId ||
        !integer(artifact.revision, 1, 2147483647) || !text(artifact.name, 256) ||
        !text(artifact.uniqueName, 256) || !/^[a-z0-9_]+$/i.test(artifact.uniqueName) ||
        !text(artifact.version, 64) || !/^\d+\.\d+\.\d+\.\d+$/.test(artifact.version) ||
        typeof artifact.managed !== 'boolean' || !integer(artifact.size, 22, maxPowerPlatformBytes) ||
        !text(artifact.sha256, 64) || !/^[a-f0-9]{64}$/.test(artifact.sha256) || !text(artifact.capturedAt, 24) ||
        !/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/.test(artifact.capturedAt) ||
        !isFinite(Date.parse(artifact.capturedAt)) ||
        new Date(artifact.capturedAt).toISOString() !== artifact.capturedAt ||
        !Array.isArray(artifact.components) || !artifact.components.length || artifact.components.length > 1000 ||
        !Array.isArray(artifact.dependencies) || artifact.dependencies.length > 1000) { fail('Invalid artifact metadata.'); }
    unique(artifact.id, ids); unique(artifact.contentId, contentIds);
    if (artifact.source !== undefined) {
      keys(artifact.source, ['tenantId', 'environmentId', 'cloud', 'label']);
      const source = artifact.source;
      if (!text(source.tenantId, 160) || !/^[a-z0-9_-]+$/i.test(source.tenantId) ||
          !text(source.environmentId, 160) || !/^[a-z0-9_-]+$/i.test(source.environmentId) ||
          !text(source.cloud, 64) || !/^[a-z][a-z0-9 ._-]*$/i.test(source.cloud) || !text(source.label, 256) ||
          Object.keys(source).some(key => {
            const value = source[key as 'tenantId' | 'environmentId' | 'cloud' | 'label'];
            return sensitive(value) || /\b[a-z][a-z0-9+.-]*:|www\.|\/\/|\\\\|[^\s]+@[^\s]+|(?:password|secret|token|key)\s*=/i.test(value);
          })) { fail('Invalid inert source provenance.'); }
    }
    const components: { [key: string]: boolean } = {};
    const dependencies: { [key: string]: boolean } = {};
    artifact.components.forEach(component => {
      keys(component, ['id', 'name', 'kind']);
      if (!identity(component.id) || !text(component.name, 512) ||
          ['flow', 'canvas', 'unsupported'].indexOf(component.kind) < 0 || sensitive(component.name)) { fail('Invalid component.'); }
      unique(component.id, components);
    });
    if (!artifact.components.some(component => component.kind !== 'unsupported')) { fail('No supported component.'); }
    artifact.dependencies.forEach(dependency => {
      keys(dependency, ['id', 'kind', 'reference', 'evidence', 'handling', 'verified'], ['resourceId']);
      if (!identity(dependency.id) || !text(dependency.kind, 128) || !text(dependency.reference) ||
          !text(dependency.evidence) || ['map', 'external', 'include', 'exclude'].indexOf(dependency.handling) < 0 ||
          typeof dependency.verified !== 'boolean' || sensitive(dependency.reference) || sensitive(dependency.evidence) ||
          (dependency.resourceId !== undefined && (dependency.handling !== 'map' || resourceIds.indexOf(dependency.resourceId) < 0)) ||
          (dependency.verified && (dependency.handling === 'map' ? !dependency.resourceId : dependency.handling !== 'include')) ||
          (/unsupported|opaque|uninspected|missing|dataverse|model-driven|not-verified|external-connector/i.test(dependency.kind) && dependency.verified)) {
        fail('Invalid dependency or unresolved verification.');
      }
      unique(dependency.id, dependencies);
    });
    inventory += artifact.components.length + artifact.dependencies.length;
    if (inventory > 10000 || sensitive(artifact.name)) { fail('Artifact inventory exceeds safe limits.'); }
  });
}

export function verifyPowerPlatformContent(content: PowerPlatformContent): void {
  keys(content, ['artifact', 'bytes']);
  const resourceIds = content.artifact && Array.isArray(content.artifact.dependencies) ?
    content.artifact.dependencies.filter(dep => dep && dep.resourceId !== undefined).map(dep => dep.resourceId) : [];
  validatePowerPlatform([content.artifact], resourceIds);
  if (!(content.bytes instanceof Uint8Array) || content.bytes.length !== content.artifact.size ||
      sha256(content.bytes) !== content.artifact.sha256) { fail('Native ZIP integrity mismatch.'); }
}

interface ZipEntry { name: string; size: number; compressed: number; start: number; method: number; }

// Count DEFLATE output before JSZip allocates it, including archives whose size headers lie.
function deflateSize(bytes: Uint8Array, start: number, length: number, expected: number): void {
  let bit = start * 8;
  const end = (start + length) * 8;
  let produced = 0;
  function read(count: number): number {
    if (bit + count > end) { fail('Truncated DEFLATE stream.'); }
    let result = 0;
    for (let i = 0; i < count; i++) { result |= ((bytes[bit >>> 3] >>> (bit & 7)) & 1) << i; bit++; }
    return result;
  }
  function tree(lengths: number[]): { [key: string]: number } {
    const counts: number[] = [];
    const next: number[] = [];
    const result: { [key: string]: number } = {};
    for (let i = 0; i <= 15; i++) { counts[i] = 0; }
    lengths.forEach(value => { if (!integer(value, 0, 15)) { fail('Invalid Huffman code.'); } counts[value]++; });
    let code = 0;
    for (let bits = 1; bits <= 15; bits++) {
      code = (code + (bits === 1 ? 0 : counts[bits - 1])) * 2;
      if (code + counts[bits] > (1 << bits)) { fail('Oversubscribed Huffman tree.'); }
      next[bits] = code;
    }
    lengths.forEach((value, symbolId) => {
      if (!value) { return; }
      let n = next[value]++;
      let reversed = 0;
      for (let i = 0; i < value; i++) { reversed = (reversed << 1) | (n & 1); n >>>= 1; }
      result[value + ':' + reversed] = symbolId;
    });
    return result;
  }
  function symbol(codes: { [key: string]: number }): number {
    let code = 0;
    for (let i = 1; i <= 15; i++) {
      code |= read(1) << (i - 1);
      const value = codes[i + ':' + code];
      if (value !== undefined) { return value; }
    }
    return fail('Invalid DEFLATE symbol.');
  }
  const lengthsBase = [3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31, 35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258];
  const lengthsExtra = [0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2, 3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0];
  const distanceBase = [1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193, 257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193, 12289, 16385, 24577];
  let final = 0;
  do {
    final = read(1);
    const type = read(2);
    if (type === 0) {
      bit = Math.ceil(bit / 8) * 8;
      const size = read(16);
      if ((size ^ read(16)) !== 65535) { fail('Invalid stored DEFLATE block.'); }
      bit += size * 8; produced += size;
      if (bit > end) { fail('Truncated DEFLATE block.'); }
    } else {
      if (type === 3) { fail('Reserved DEFLATE block.'); }
      let literalLengths: number[] = [];
      let distanceLengths: number[] = [];
      if (type === 1) {
        for (let i = 0; i < 288; i++) { literalLengths.push(i < 144 ? 8 : i < 256 ? 9 : i < 280 ? 7 : 8); }
        for (let i = 0; i < 32; i++) { distanceLengths.push(5); }
      } else {
        const literalCount = read(5) + 257;
        const distanceCount = read(5) + 1;
        const codeCount = read(4) + 4;
        if (literalCount > 286 || distanceCount > 30) { fail('Invalid DEFLATE tree size.'); }
        // RFC 1951 code-length alphabet order.
        const alphabet = [16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15];
        const codeLengths: number[] = [];
        for (let i = 0; i < alphabet.length; i++) { codeLengths[i] = 0; }
        for (let i = 0; i < codeCount; i++) { codeLengths[alphabet[i]] = read(3); }
        const codes = tree(codeLengths);
        const combined: number[] = [];
        while (combined.length < literalCount + distanceCount) {
          const lengthSymbol = symbol(codes);
          if (lengthSymbol < 16) { combined.push(lengthSymbol); } else {
            if (lengthSymbol === 16 && !combined.length) { fail('Invalid DEFLATE repeat.'); }
            const repeat = lengthSymbol === 16 ? read(2) + 3 : lengthSymbol === 17 ? read(3) + 3 : read(7) + 11;
            const previous = lengthSymbol === 16 ? combined[combined.length - 1] : 0;
            for (let i = 0; i < repeat; i++) { combined.push(previous); }
          }
          if (combined.length > literalCount + distanceCount) { fail('DEFLATE tree overflow.'); }
        }
        literalLengths = combined.slice(0, literalCount); distanceLengths = combined.slice(literalCount);
      }
      if (!literalLengths[256]) { fail('Missing DEFLATE end marker.'); }
      const literalTree = tree(literalLengths);
      const distanceTree = tree(distanceLengths);
      let value = symbol(literalTree);
      while (value !== 256) {
        if (value < 256) { produced++; } else {
          if (value > 285) { fail('Invalid DEFLATE length.'); }
          const size = lengthsBase[value - 257] + read(lengthsExtra[value - 257]);
          const distance = symbol(distanceTree);
          if (distance > 29) { fail('Invalid DEFLATE distance.'); }
          const offset = distanceBase[distance] + read(distance < 4 ? 0 : Math.floor(distance / 2) - 1);
          if (offset > produced) { fail('Invalid DEFLATE back reference.'); }
          produced += size;
        }
        if (produced > expected) { fail('ZIP expansion limit or size mismatch.'); }
        value = symbol(literalTree);
      }
    }
    if (produced > expected) { fail('ZIP expansion limit or size mismatch.'); }
  } while (!final);
  if (produced !== expected || Math.ceil(bit / 8) !== start + length) { fail('ZIP expanded size mismatch.'); }
}

function inspectDirectory(bytes: Uint8Array): ZipEntry[] {
  if (!(bytes instanceof Uint8Array) || bytes.length < 22 || bytes.length > maxPowerPlatformBytes) { fail('Invalid or oversized native ZIP.'); }
  function u16(offset: number): number { return bytes[offset] | (bytes[offset + 1] << 8); }
  function u32(offset: number): number { return (u16(offset) + u16(offset + 2) * 65536) >>> 0; }
  function name(offset: number, size: number): string {
    let encoded = '';
    for (let i = 0; i < size; i++) { encoded += '%' + ('0' + bytes[offset + i].toString(16)).slice(-2); }
    try { return decodeURIComponent(encoded); } catch (error) { return fail('Unsupported ZIP filename encoding.'); }
  }
  function extra(offset: number, size: number): void {
    const extraEnd = offset + size;
    while (offset < extraEnd) {
      if (offset + 4 > extraEnd || offset + 4 + u16(offset + 2) > extraEnd || u16(offset) === 1 ||
          u16(offset) === 0x7075 || u16(offset) === 0x6375) { fail('Unsupported ZIP extra field.'); }
      offset += 4 + u16(offset + 2);
    }
  }
  let end = bytes.length - 22;
  while (end >= Math.max(0, bytes.length - 65557) && u32(end) !== 0x06054b50) { end--; }
  if (end < 0 || u32(end) !== 0x06054b50 || end + 22 + u16(end + 20) !== bytes.length ||
      u16(end + 4) || u16(end + 6) || u16(end + 8) !== u16(end + 10)) { fail('Invalid ZIP directory.'); }
  const count = u16(end + 10);
  let at = u32(end + 16);
  if (!count || count > 1000 || at + u32(end + 12) !== end) { fail('ZIP directory limits exceeded.'); }
  const directory = at;
  const entries: ZipEntry[] = [];
  const seen: { [key: string]: boolean } = {};
  let total = 0;
  let localEnd = 0;
  for (let i = 0; i < count; i++) {
    if (at + 46 > end || u32(at) !== 0x02014b50) { fail('Malformed ZIP directory entry.'); }
    const flags = u16(at + 8), method = u16(at + 10), compressed = u32(at + 20), size = u32(at + 24);
    const nameSize = u16(at + 28), extraSize = u16(at + 30), commentSize = u16(at + 32), local = u32(at + 42);
    const next = at + 46 + nameSize + extraSize + commentSize;
    if (next > end || !nameSize || nameSize > 512 || flags & ~0x080e || (method !== 0 && method !== 8) ||
        u16(at + 34) || size > maxPowerPlatformBytes || (total += size) > maxExpanded) { fail('Unsupported or oversized ZIP entry.'); }
    const filename = name(at + 46, nameSize);
    if (!text(filename, 512) || /[\\:%?#<>"|*]/.test(filename) || filename.charAt(0) === '/' ||
        filename.split('/').some(part => part === '.' || part === '..' || /[ .]$/.test(part) ||
          /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(part)) ||
        /\/\//.test(filename)) { fail('Unsafe ZIP entry path.'); }
    unique(filename, seen);
    extra(at + 46 + nameSize, extraSize);
    const unixType = (u32(at + 38) >>> 16) & 0xf000;
    if (unixType && unixType !== 0x8000 && unixType !== 0x4000) { fail('Unsupported ZIP special entry.'); }
    if (local !== localEnd || local + 30 > directory || u32(local) !== 0x04034b50 ||
        u16(local + 6) !== flags || u16(local + 8) !== method || u16(local + 26) !== nameSize) { fail('Invalid or overlapping ZIP local entry.'); }
    const localExtra = u16(local + 28);
    const start = local + 30 + nameSize + localExtra;
    if (start + compressed > directory || name(local + 30, nameSize) !== filename) { fail('Invalid ZIP local path or size.'); }
    extra(local + 30 + nameSize, localExtra);
    if (!(flags & 8) && (u32(local + 14) !== u32(at + 16) ||
        u32(local + 18) !== compressed || u32(local + 22) !== size)) { fail('ZIP header size mismatch.'); }
    localEnd = start + compressed;
    if (flags & 8) {
      const descriptor = localEnd + (u32(localEnd) === 0x08074b50 ? 4 : 0);
      if (descriptor + 12 > directory || u32(descriptor) !== u32(at + 16) ||
          u32(descriptor + 4) !== compressed || u32(descriptor + 8) !== size) { fail('Invalid ZIP data descriptor.'); }
      localEnd = descriptor + 12;
    }
    if (/\/$/.test(filename) && (size || compressed)) { fail('Invalid ZIP directory payload.'); }
    if (method === 0 && compressed !== size) { fail('ZIP stored size mismatch.'); }
    if (method === 8) { deflateSize(bytes, start, compressed, size); }
    entries.push({ name: filename, size, compressed, start, method });
    at = next;
  }
  if (at !== end || localEnd !== directory) { fail('Unexpected ZIP directory content.'); }
  return entries;
}

function parseXml(source: string): Document {
  if (source.length > maxText || /<!DOCTYPE|<!ENTITY/i.test(source) || sensitive(source)) { fail('Unsafe native XML.'); }
  let doc: Document;
  const errors: string[] = [];
  const report = (message: string): void => { errors.push('Invalid XML'); };
  const Parser = DOMParser as {
    new (options?: { errorHandler: { warning: (message: string) => void; error: (message: string) => void; fatalError: (message: string) => void } }): DOMParser;
  };
  try {
    doc = new Parser({ errorHandler: { warning: report, error: report, fatalError: report } }).parseFromString(source, 'application/xml');
  } catch (error) { return fail('Malformed native XML.'); }
  if (!doc || !doc.documentElement || errors.length || doc.getElementsByTagName('parsererror').length) { fail('Malformed native XML.'); }
  return doc;
}
function elements(node: Document | Element, tag: string): Element[] {
  const values = node.getElementsByTagName(tag);
  const result: Element[] = [];
  for (let i = 0; i < values.length; i++) { result.push(values.item(i)); }
  return result;
}
function xmlText(node: Document | Element, tag: string): string {
  const matches = elements(node, tag);
  return matches.length ? (matches[0].textContent || '').trim() : '';
}
function nativeGuid(value: string): string {
  const matches = (value || '').match(guidPattern);
  return matches && matches.length === 1 ? matches[0].toLowerCase() : '';
}
function newId(): string {
  const random = new Uint8Array(16);
  window.crypto.getRandomValues(random);
  let value = '';
  for (let i = 0; i < random.length; i++) { value += ('0' + random[i].toString(16)).slice(-2); }
  return 'pp-' + value;
}

/** Inspect only; bytes remain the original native solution, never a reconstructed export. */
export async function inspectPowerPlatformPackage(bytes: Uint8Array, previous?: PowerPlatformArtifact): Promise<PowerPlatformContent> {
  if (!(bytes instanceof Uint8Array) || bytes.length < 22 || bytes.length > maxPowerPlatformBytes) { fail('Invalid or oversized native ZIP.'); }
  const original = new Uint8Array(bytes);
  const entries = inspectDirectory(original);
  if (previous) {
    validatePowerPlatform([previous], previous.dependencies.filter(dep => dep.resourceId !== undefined).map(dep => dep.resourceId));
  }
  const archive = await JSZip.loadAsync(original, { checkCRC32: true, createFolders: false });
  const dependencies: PowerPlatformDependency[] = [];
  const components: PowerPlatformComponent[] = [];
  function secretProperty(key: string, value: JsonValue): void {
    if (/^(?:password|passwd|client_secret|clientsecret|access_token|refresh_token|accountkey|sharedaccesskey|authorization)$/i.test(key) &&
        value && (typeof value !== 'string' || !/^@|\$\{/.test(value))) { fail('Secret literals prevent capture.'); }
  }
  function dependency(kind: string, reference: string, evidence: string, handling: 'map' | 'external' | 'include' | 'exclude' = 'external'): void {
    if (!text(reference) || !text(evidence) || sensitive(reference) || sensitive(evidence)) { fail('Unsafe or oversized dependency evidence.'); }
    if (dependencies.length >= 1000) { fail('Dependency inventory limit exceeded.'); }
    const id = 'dependency-' + sha256(JSON.stringify([kind, reference, evidence]));
    if (dependencies.some(item => item.id === id)) { return; }
    dependencies.push({ id, kind, reference, evidence, handling, verified: false });
  }
  function component(id: string, name: string, kind: 'flow' | 'canvas' | 'unsupported'): void {
    const existing = components.filter(item => item.id === id)[0];
    if (existing) { if (existing.kind !== kind) { fail('Conflicting native component identity.'); } return; }
    components.push({ id, name, kind });
  }
  async function readText(entry: ZipEntry): Promise<string> {
    if (entry.size > maxText) { fail('Native XML or JSON exceeds inspection limit.'); }
    const value = await archive.file(entry.name).async('string');
    if (value.indexOf('\ufffd') >= 0 || sensitive(value)) { fail('Secret literals, signed URLs or invalid text prevent capture.'); }
    return value;
  }
  const solutionEntry = entries.filter(entry => entry.name === 'solution.xml')[0];
  if (!solutionEntry) { fail('Native solution.xml is required.'); }
  const solution = parseXml(await readText(solutionEntry));
  if (solution.documentElement.nodeName !== 'ImportExportXml' || elements(solution, 'SolutionManifest').length !== 1) { fail('Invalid native solution manifest.'); }
  const manifest = elements(solution, 'SolutionManifest')[0];
  const uniqueName = xmlText(manifest, 'UniqueName'), version = xmlText(manifest, 'Version'), managed = xmlText(manifest, 'Managed');
  if (managed !== '0' && managed !== '1') { fail('Invalid native managed flag.'); }
  let displayName = uniqueName;
  const localized = elements(manifest, 'LocalizedName');
  if (localized.length) { displayName = localized[0].getAttribute('description') || uniqueName; }
  if (previous && previous.uniqueName.toLowerCase() !== uniqueName.toLowerCase()) { fail('Recapture must retain the native solution identity.'); }
  const supportedRoots: { [key: string]: string } = {};
  const namedCanvasRoots: string[] = [];
  elements(manifest, 'RootComponent').forEach(root => {
    const type = root.getAttribute('type') || '';
    const id = nativeGuid(root.getAttribute('id') || '');
    const schema = root.getAttribute('schemaName') || id || 'Unidentified Native Component';
    if (type === '29' || type === '300') {
      if (type === '300' && !id && root.getAttribute('schemaName')) { namedCanvasRoots.push(schema); return; }
      if (!id) { fail('Supported native component is missing a GUID.'); }
      supportedRoots[id] = type === '29' ? 'flow' : 'canvas';
    } else if (type === '380' || type === '381' || type === '10034') {
      dependency(type === '10034' ? 'connection-reference' : 'environment-variable', schema, 'solution.xml:RootComponent[type=' + type + ']');
    } else {
      component(id || 'unsupported-' + components.length, schema, 'unsupported');
      dependency('unsupported-native-component', schema, 'solution.xml:RootComponent[type=' + type + ']');
    }
  });
  elements(manifest, 'MissingDependency').forEach((missing, index) => {
    const required = elements(missing, 'Required')[0];
    dependency('missing-native-dependency', required ?
      (required.getAttribute('schemaName') || required.getAttribute('id') || required.getAttribute('displayName') || 'Required Native Component') :
      'Required Native Component', 'solution.xml:MissingDependency[' + index + ']');
  });
  let customizations: Document;
  function inspectXml(doc: Document, filename: string): void {
    const all = doc.getElementsByTagName('*');
    if (all.length > 20000) { fail('Native XML inspection limit exceeded.'); }
    for (let i = 0; i < all.length; i++) {
      const element = all.item(i);
      const tag = element.nodeName.toLowerCase();
      const evidence = filename + ':' + element.nodeName + '[' + i + ']';
      secretProperty(tag, (element.textContent || '').trim());
      for (let a = 0; a < element.attributes.length; a++) {
        const attribute = element.attributes.item(a);
        secretProperty(attribute.name, attribute.value);
        if (sensitive(attribute.value)) { fail('Unsafe native XML value.'); }
      }
      if (/^(?:connectionreference|environmentvariabledefinition|environmentvariablevalue)$/.test(tag)) {
        dependency(tag === 'connectionreference' ? 'connection-reference' : 'environment-variable',
          element.getAttribute('connectionreferencelogicalname') || element.getAttribute('schemaname') ||
          xmlText(element, 'schemaname') || tag, evidence);
      }
      if (element.childNodes.length === 1 && (element.firstChild.nodeType === 3 || element.firstChild.nodeType === 4)) {
        const value = (element.textContent || '').trim();
        if (sensitive(value)) { fail('Unsafe native XML value.'); }
        if (/https?:\/\//i.test(value)) { dependency('hardcoded-url', value, evidence); }
      }
    }
  }
  const customizationEntry = entries.filter(entry => entry.name === 'customizations.xml')[0];
  if (customizationEntry) {
    customizations = parseXml(await readText(customizationEntry));
    inspectXml(customizations, customizationEntry.name);
    ['Entity', 'AppModule', 'SystemForm'].forEach(tag => elements(customizations, tag).forEach((element, index) => {
      const id = nativeGuid(element.getAttribute('Name') || element.getAttribute('Id') || '') || 'unsupported-' + components.length;
      component(id, element.getAttribute('Name') || tag, 'unsupported');
      dependency('unsupported-' + (tag === 'Entity' ? 'dataverse' : 'model-driven'), tag, 'customizations.xml:' + tag + '[' + index + ']');
    }));
  }
  let visits = 0;
  const inspectedNamedCanvas: string[] = [];
  function walk(value: JsonValue, path: string, depth: number): void {
    if (++visits > 30000 || depth > 40 || path.length > 1600) { fail('Flow JSON inspection limit exceeded.'); }
    if (typeof value === 'string') {
      if (value.length > 32768 || sensitive(value)) { fail('Unsafe flow literal.'); }
      const evidence = path;
      if (/shared_(?:commondataservice|dynamicscrmonline)|dataverse/i.test(value)) { dependency('unsupported-dataverse', value, evidence); } else if (/shared_sharepointonline/i.test(value)) {
        dependency('sharepoint-connector', value, evidence);
      } else if (/shared_[a-z0-9]+/i.test(value)) { dependency('external-connector', value, evidence); }
      if (/connectionreferences|connectionreference|connectionname|connectionid/i.test(path)) { dependency('connection-reference', value, evidence); }
      if (/environmentvariable|environmentvariables/i.test(path) || /@parameters\(/i.test(value)) { dependency('environment-variable', value, evidence); }
      if (/(?:^|\.)(?:dataset|siteaddress|siteurl)$/i.test(path)) { dependency('sharepoint-site', value, evidence, 'map'); }
      if (/(?:^|\.)(?:table|listid|listname)$/i.test(path)) { dependency('sharepoint-list', value, evidence, 'map'); }
      if (/https?:\/\//i.test(value)) { dependency('hardcoded-url', value, evidence); }
      if (/workflowreference|workflowid|childflow/i.test(path) || /^(?:workflow|invokeflow)$/i.test(value)) { dependency('child-flow', value, evidence); }
    } else if (value && typeof value === 'object') {
      Object.keys(value).forEach(key => {
        if (key.length > 256 || /[\u0000-\u001f]/.test(key) || sensitive(key)) { fail('Unsafe flow property name.'); }
        const child = (value as JsonObject)[key];
        secretProperty(key, child);
        walk(child, path + '.' + key, depth + 1);
      });
    }
  }
  for (const entry of entries) {
    if (/\/$/.test(entry.name) || entry.name === 'solution.xml' || entry.name === 'customizations.xml') { continue; }
    const isFlow = /^Workflows\/[^/]+\.json$/i.test(entry.name);
    const isCanvas = /^CanvasApps\/[^/]+\.msapp$/i.test(entry.name);
    if (isFlow || isCanvas) {
      let id = nativeGuid(entry.name);
      let nativeCanvasName = '';
      let nativePayloadMatch = false;
      if (customizations && isFlow) {
        elements(customizations, 'Workflow').forEach(workflow => {
          if (xmlText(workflow, 'JsonFileName').replace(/^\//, '') !== entry.name) { return; }
          const xmlId = nativeGuid(workflow.getAttribute('WorkflowId') || '');
          if (id && xmlId && id !== xmlId) { fail('Conflicting native workflow GUID.'); }
          id = xmlId || id;
          nativePayloadMatch = !!xmlId;
        });
      }
      if (customizations && isCanvas) {
        elements(customizations, 'CanvasApp').forEach(canvas => {
          if (xmlText(canvas, 'DocumentUri').replace(/^\//, '') !== entry.name) { return; }
          nativeCanvasName = canvas.getAttribute('Name') || xmlText(canvas, 'Name');
          const xmlId = nativeGuid(canvas.getAttribute('CanvasAppId') || canvas.getAttribute('Id') ||
            xmlText(canvas, 'CanvasAppId') || xmlText(canvas, 'AppId'));
          if (id && xmlId && id !== xmlId) { fail('Conflicting native canvas GUID.'); }
          id = xmlId || id;
          nativePayloadMatch = !!xmlId;
        });
      }
      if (!id) { fail('Native flow or canvas filename lacks an unambiguous GUID.'); }
      const namedCanvas = isCanvas && namedCanvasRoots.indexOf(nativeCanvasName) >= 0;
      if (supportedRoots[id] ? supportedRoots[id] !== (isFlow ? 'flow' : 'canvas') : !namedCanvas && !nativePayloadMatch) {
        fail('Native payload GUID does not match the solution component inventory.');
      }
      if (namedCanvas) { inspectedNamedCanvas.push(nativeCanvasName); }
      component(id, entry.name, isFlow ? 'flow' : 'canvas');
      if (isCanvas) { dependency('opaque-canvas-not-verified', entry.name, entry.name + ': Native msapp is opaque; dependencies are Not Verified.'); } else {
        let flow: JsonObject;
        try { flow = JSON.parse(await readText(entry)); } catch (error) { fail('Malformed or unsafe native flow JSON.'); }
        if (!flow || typeof flow !== 'object' || Array.isArray(flow)) { fail('Native flow JSON must be an object.'); }
        dependency('flow-inspection-not-verified', entry.name, entry.name + ': Static inspection is not live verification.');
        walk(flow, entry.name + ':$', 0);
      }
    } else if (/\.xml$|\.json$/i.test(entry.name)) {
      const source = await readText(entry);
      if (/\.xml$/i.test(entry.name)) { inspectXml(parseXml(source), entry.name); } else {
        try { JSON.parse(source); } catch (error) { fail('Malformed native JSON.'); }
      }
      dependency('uninspected-native-file', entry.name, entry.name + ': Outside supported flow/canvas inspection.');
    } else {
      dependency('uninspected-native-file', entry.name, entry.name + ': Opaque native payload.');
    }
  }
  Object.keys(supportedRoots).forEach(id => {
    if (!components.some(item => item.id === id && item.kind === supportedRoots[id])) {
      component(id, id, 'unsupported');
      dependency('missing-native-payload', id, 'solution.xml: Native component payload could not be inspected.');
    }
  });
  namedCanvasRoots.forEach(name => {
    if (inspectedNamedCanvas.indexOf(name) < 0) {
      component('unsupported-canvas-' + components.length, name, 'unsupported');
      dependency('missing-native-payload', name, 'solution.xml: Named canvas payload could not be matched to a native GUID.');
    }
  });
  const artifact: PowerPlatformArtifact = {
    id: previous ? previous.id : newId(), contentId: newId(), revision: previous ? previous.revision + 1 : 1,
    name: displayName, uniqueName, version, managed: managed === '1', size: original.length,
    sha256: sha256(original), capturedAt: new Date().toISOString(), components, dependencies
  };
  const content = { artifact, bytes: original };
  verifyPowerPlatformContent(content);
  return content;
}

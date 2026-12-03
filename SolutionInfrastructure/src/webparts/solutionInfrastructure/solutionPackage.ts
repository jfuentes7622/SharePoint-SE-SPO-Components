import * as JSZip from 'jszip';
import { sha256 } from 'js-sha256';
import {
  SolutionDefinition, SolutionDocument, parseSolution, validateSolution, validateDocument, documentExtension,
  maxDocumentBytes, maxDocumentTotalBytes, maxDocuments, pendingColumnResolution
} from './engine';
import { OperationsPackage, validateOperations } from './operationsModel';
import { IssueAttachmentContent, attachmentEntry, verifyAttachment, maxPackageAttachmentFiles } from './issueEvidence';
import { MigrationManifest, MigrationFile, MigrationFileContent, maxMigrationFiles, validateMigration } from './migrationModel';
import { PowerPlatformContent, verifyPowerPlatformContent, maxPowerPlatformArtifacts, inspectPowerPlatformPackage } from './powerPlatform';
import { PortableSettings, validatePortableSettings, importPortableSettings, exportPortableSettings, maxPortableSettingsBytes } from './portableSettings';

export interface DocumentContent { document: SolutionDocument; bytes: Uint8Array; }
export interface SolutionPackage {
  portableSettings?: PortableSettings;
  powerPlatformContents?: PowerPlatformContent[];
  solution: SolutionDefinition; contents: DocumentContent[]; operations?: OperationsPackage; issueAttachments?: IssueAttachmentContent[];
  migration?: MigrationManifest; migrationFiles?: MigrationFileContent[];
}
export const maxPackageBytes: number = maxDocumentTotalBytes + 8000000;
export function migrationFileEntry(manifest: MigrationManifest, file: MigrationFile): string {
  return manifest.scope === 'deploymentContent' ? 'deployment-files/' + file.resourceId + '/' + file.sourceItemId + '/' +
    file.path.split('/').map(part => encodeURIComponent(part)).join('/') : 'migration-files/' + file.id + '.bin';
}

export function documentEntry(document: SolutionDocument): string {
  validateDocument(document);
  return 'documents/' + document.id + '-' + document.contentId + '.' + documentExtension(document.name);
}

export function verifyDocumentContent(document: SolutionDocument, bytes: Uint8Array): void {
  validateDocument(document);
  if (!(bytes instanceof Uint8Array) || bytes.length !== document.size || sha256(bytes) !== document.sha256) {
    throw new Error('Document size or SHA256 mismatch: ' + document.name + '. No replacement version is substituted.');
  }
}

export function verifyPackage(value: SolutionPackage): void {
  validateSolution(value.solution);
  if (value.portableSettings !== undefined) { validatePortableSettings(value.portableSettings, value.solution.id); }
  const platform = value.powerPlatformContents || [];
  const artifacts = value.solution.powerPlatform || [];
  if (!Array.isArray(platform) || platform.length !== artifacts.length) { throw new Error('Power Platform package contents do not match the definition.'); }
  artifacts.forEach(artifact => {
    const matches = platform.filter(content => content.artifact.id === artifact.id);
    if (matches.length !== 1 || JSON.stringify(matches[0].artifact) !== JSON.stringify(artifact)) {
      throw new Error('Power Platform artifact metadata does not match the package manifest.');
    }
    verifyPowerPlatformContent(matches[0]);
  });
  if (value.migration) { validateMigration(value.migration, value.solution, value.migrationFiles || []); }
  if (!value.migration && value.migrationFiles !== undefined) { throw new Error('Migration file contents require a current-state migration manifest.'); }
  if (value.operations) { validateOperations(value.operations, value.solution.id); }
  if (pendingColumnResolution(value.solution)) { throw new Error('Complete the pending column replacement or recreation before importing or exporting a portable solution package.'); }
  const documents = value.solution.documents || [];
  if (!Array.isArray(value.contents) || value.contents.length !== documents.length) { throw new Error('Package document contents do not match its associations.'); }
  documents.forEach(document => {
    const matches = value.contents.filter(content => content.document.id === document.id);
    if (matches.length !== 1 || JSON.stringify(matches[0].document) !== JSON.stringify(document)) { throw new Error('Package document metadata mismatch.'); }
    verifyDocumentContent(document, matches[0].bytes);
  });
  const evidence = value.issueAttachments || [];
  const manifests = value.operations && value.operations.issues ? value.operations.issues.issues.reduce<IssueAttachmentContent[]>((result, issue) =>
    result.concat((issue.attachments || []).map(attachment => ({ issueKey: issue.key, attachment, bytes: undefined }))), []) : [];
  if (!Array.isArray(evidence) || evidence.length !== manifests.length || evidence.length > maxPackageAttachmentFiles ||
      value.contents.reduce((total, content) => total + content.bytes.length, 0) + evidence.reduce((total, content) => total + content.bytes.length, 0) +
      (value.migrationFiles || []).reduce((total, content) => total + content.bytes.length, 0) +
      platform.reduce((total, content) => total + content.bytes.length, 0) > maxDocumentTotalBytes) {
    throw new Error('Package supporting files are missing/unregistered or exceed 500 evidence files / 100 MB combined binary contents.');
  }
  manifests.forEach(manifest => {
    const matches = evidence.filter(content => content.issueKey === manifest.issueKey && content.attachment.name === manifest.attachment.name);
    if (matches.length !== 1 || JSON.stringify(matches[0].attachment) !== JSON.stringify(manifest.attachment)) { throw new Error('Issue evidence associations do not match the package manifest.'); }
    verifyAttachment(manifest.attachment, matches[0].bytes);
  });
}

// STORE-only packages bound memory before JSZip reads any payload. Office files already contain compressed data.
function inspectArchive(bytes: Uint8Array): string[] {
  if (!(bytes instanceof Uint8Array) || bytes.length < 22 || bytes.length > maxPackageBytes) { throw new Error('Invalid ZIP size; packages must not exceed 108 MB.'); }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (end >= Math.max(0, bytes.length - 65557) && view.getUint32(end, true) !== 0x06054b50) { end--; }
  if (end < 0 || view.getUint32(end, true) !== 0x06054b50 || end + 22 + view.getUint16(end + 20, true) !== bytes.length) { throw new Error('Invalid ZIP directory.'); }
  const count = view.getUint16(end + 10, true);
  const directorySize = view.getUint32(end + 12, true);
  const directoryStart = view.getUint32(end + 16, true);
  if (view.getUint16(end + 4, true) || view.getUint16(end + 6, true) ||
      view.getUint16(end + 8, true) !== count || !count || count > maxDocuments + maxPackageAttachmentFiles + maxMigrationFiles + maxPowerPlatformArtifacts + 4 || directoryStart + directorySize !== end) {
    throw new Error('Split, ZIP64 or oversized ZIP directories are not supported.');
  }
  const names: string[] = [];
  let position = directoryStart;
  let localEnd = 0;
  let total = 0;
  for (let index = 0; index < count; index++) {
    if (position + 46 > end || view.getUint32(position, true) !== 0x02014b50) { throw new Error('Invalid ZIP entry.'); }
    const flags = view.getUint16(position + 8, true);
    const compressed = view.getUint32(position + 20, true);
    const size = view.getUint32(position + 24, true);
    const nameLength = view.getUint16(position + 28, true);
    const local = view.getUint32(position + 42, true);
    const next = position + 46 + nameLength + view.getUint16(position + 30, true) + view.getUint16(position + 32, true);
    if (next > end || flags & ~0x800 || view.getUint16(position + 10, true) !== 0 || compressed !== size ||
        local !== localEnd || local + 30 + nameLength > directoryStart) { throw new Error('Use an unmodified STORE-format solution package; encryption, compression and overlapping entries are not supported.'); }
    let name = '';
    for (let char = 0; char < nameLength; char++) { name += String.fromCharCode(bytes[position + 46 + char]); }
    if (!/^(solution\.json|operations\.json|migration\.json|portable-settings\.json|migration-files\/[a-f0-9]{32}\.bin|deployment-files\/[A-Za-z0-9][A-Za-z0-9_-]{0,79}\/[1-9][0-9]{0,9}\/[A-Za-z0-9_%!'().~*-]+(?:\/[A-Za-z0-9_%!'().~*-]+)*|power-platform\/pp-[a-f0-9]{32}-pp-[a-f0-9]{32}\.zip|documents\/[a-f0-9]{32}-[a-f0-9]{32}\.(docx|xlsx|pptx|pdf|txt|png|jpg|jpeg|gif|webp|svg|ico|html|htm|css|json|xml)|issue-attachments\/[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}\/[a-f0-9]{32}-[a-f0-9]{64}\.(docx|xlsx|pptx|pdf|txt|png|jpg|jpeg))$/.test(name) || /(?:^|\/)\.\.?(?:\/|$)/.test(name) || names.indexOf(name) >= 0) {
      throw new Error('Unexpected, duplicate or unsafe ZIP path.');
    }
    if (size > (name === 'portable-settings.json' ? maxPortableSettingsBytes : name === 'solution.json' || name === 'migration.json' ? 5000000 : name === 'operations.json' ? 2000000 : maxDocumentBytes)) { throw new Error('ZIP entry exceeds its size limit.'); }
    total += size;
    if (total > maxDocumentTotalBytes + 7000000) { throw new Error('ZIP contents exceed the package limit.'); }
    if (view.getUint32(local, true) !== 0x04034b50 || view.getUint16(local + 6, true) !== flags ||
        view.getUint16(local + 8, true) !== 0 || view.getUint32(local + 14, true) !== view.getUint32(position + 16, true) ||
        view.getUint32(local + 18, true) !== size || view.getUint32(local + 22, true) !== size || view.getUint16(local + 26, true) !== nameLength) {
      throw new Error('ZIP local headers disagree with the directory.');
    }
    for (let char = 0; char < nameLength; char++) {
      if (bytes[local + 30 + char] !== bytes[position + 46 + char]) { throw new Error('ZIP filename mismatch.'); }
    }
    localEnd = local + 30 + nameLength + view.getUint16(local + 28, true) + size;
    if (localEnd > directoryStart) { throw new Error('ZIP payload is out of bounds.'); }
    names.push(name); position = next;
  }
  if (position !== end || localEnd !== directoryStart || names.indexOf('solution.json') < 0) { throw new Error('ZIP contains unregistered or missing entries.'); }
  return names;
}

export async function exportPackage(value: SolutionPackage): Promise<Uint8Array> {
  verifyPackage(value);
  for (const content of value.powerPlatformContents || []) { await verifyPowerPlatformInventory(content); }
  const zip = new JSZip();
  zip.file('solution.json', JSON.stringify(value.solution, undefined, 2), { createFolders: false });
  if (value.portableSettings) { zip.file('portable-settings.json', exportPortableSettings(value.portableSettings), { createFolders: false }); }
  if (value.operations) { zip.file('operations.json', JSON.stringify(value.operations), { createFolders: false }); }
  if (value.migration) { zip.file('migration.json', JSON.stringify(value.migration), { createFolders: false }); }
  (value.migrationFiles || []).forEach(content => zip.file(migrationFileEntry(value.migration,
    value.migration.files.filter(file => file.id === content.fileId)[0]), content.bytes, { createFolders: false }));
  (value.issueAttachments || []).forEach(content => zip.file(attachmentEntry(content), content.bytes, { createFolders: false }));
  value.contents.forEach(content => zip.file(documentEntry(content.document), content.bytes, { createFolders: false }));
  (value.powerPlatformContents || []).forEach(content => zip.file('power-platform/' + content.artifact.id + '-' +
    content.artifact.contentId + '.zip', content.bytes, { createFolders: false }));
  const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
  inspectArchive(bytes);
  return bytes;
}

export async function verifyPowerPlatformInventory(content: PowerPlatformContent): Promise<void> {
  verifyPowerPlatformContent(content);
  const artifact = content.artifact;
  const inspected = (await inspectPowerPlatformPackage(content.bytes, artifact)).artifact;
  if (inspected.name !== artifact.name || inspected.uniqueName !== artifact.uniqueName || inspected.version !== artifact.version ||
    inspected.managed !== artifact.managed ||
    JSON.stringify(inspected.components.map(value => [value.id, value.name, value.kind])) !==
      JSON.stringify(artifact.components.map(value => [value.id, value.name, value.kind])) ||
    JSON.stringify(inspected.dependencies.map(value => [value.id, value.kind, value.reference, value.evidence])) !==
      JSON.stringify(artifact.dependencies.map(value => [value.id, value.kind, value.reference, value.evidence]))) {
    throw new Error('Power Platform inventory does not match the native package. Recapture the original export.');
  }
}
export async function importPackage(bytes: Uint8Array): Promise<SolutionPackage> {
  const names = inspectArchive(bytes);
  const zip = await JSZip.loadAsync(bytes, { checkCRC32: true, createFolders: false });
  const solution = parseSolution(await zip.file('solution.json').async('string'));
  const portableSettings = names.indexOf('portable-settings.json') >= 0 ?
    importPortableSettings(await zip.file('portable-settings.json').async('string'), solution.id) : undefined;
  const documents = solution.documents || [];
  const powerPlatformContents: PowerPlatformContent[] = [];
  for (const artifact of solution.powerPlatform || []) {
    const entry = 'power-platform/' + artifact.id + '-' + artifact.contentId + '.zip';
    if (names.indexOf(entry) < 0) { throw new Error('Missing native Power Platform package: ' + artifact.name); }
    const content = { artifact, bytes: await zip.file(entry).async('uint8array') };
    await verifyPowerPlatformInventory(content); powerPlatformContents.push(content);
  }
  const operations: OperationsPackage = names.indexOf('operations.json') >= 0 ? JSON.parse(await zip.file('operations.json').async('string')) : undefined;
  const migration: MigrationManifest = names.indexOf('migration.json') >= 0 ? JSON.parse(await zip.file('migration.json').async('string')) : undefined;
  const migrationFiles: MigrationFileContent[] = [];
  if (migration) {
    if (!Array.isArray(migration.files) || migration.files.length > maxMigrationFiles) { throw new Error('Invalid migration file manifest.'); }
    for (const file of migration.files) {
      if (!file || typeof file.id !== 'string' || !/^[a-f0-9]{32}$/.test(file.id)) { throw new Error('Invalid migration file identity.'); }
      const entry = migrationFileEntry(migration, file);
      if (names.indexOf(entry) < 0) { throw new Error('Missing migration content in ZIP.'); }
      migrationFiles.push({ fileId: file.id, bytes: await zip.file(entry).async('uint8array') });
    }
  }
  if (operations) { validateOperations(operations, solution.id); }
  const issueAttachments: IssueAttachmentContent[] = [];
  if (operations && operations.issues) {
    for (const issue of operations.issues.issues) {
      for (const attachment of issue.attachments || []) {
        const content: IssueAttachmentContent = { issueKey: issue.key, attachment, bytes: undefined };
        const entry = attachmentEntry(content);
        if (names.indexOf(entry) < 0) { throw new Error('Missing supporting file in ZIP: ' + attachment.name); }
        content.bytes = await zip.file(entry).async('uint8array');
        verifyAttachment(attachment, content.bytes); issueAttachments.push(content);
      }
    }
  }
  if (names.length !== documents.length + powerPlatformContents.length + issueAttachments.length + migrationFiles.length + 1 + (operations ? 1 : 0) + (migration ? 1 : 0) + (portableSettings ? 1 : 0)) {
    throw new Error('ZIP file count does not match the document/evidence/migration manifest.');
  }
  const contents: DocumentContent[] = [];
  for (const document of documents) {
    const entry = documentEntry(document);
    if (names.indexOf(entry) < 0) { throw new Error('Missing document in ZIP: ' + document.name); }
    const data = await zip.file(entry).async('uint8array');
    verifyDocumentContent(document, data);
    contents.push({ document, bytes: data });
  }
  const result: SolutionPackage = { solution, contents, ...(portableSettings ? { portableSettings } : {}), ...(operations ? { operations } : {}), ...(issueAttachments.length ? { issueAttachments } : {}),
    ...(migration ? { migration, migrationFiles } : {}), ...(powerPlatformContents.length ? { powerPlatformContents } : {}) };
  verifyPackage(result);
  return result;
}

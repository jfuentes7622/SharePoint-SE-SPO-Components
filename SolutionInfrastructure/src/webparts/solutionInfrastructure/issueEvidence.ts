import { documentExtensions, documentExtension, maxDocumentBytes } from './engine';
import { sha256 } from 'js-sha256';

export const maxIssueAttachmentFiles: number = 20;
export const maxIssueAttachmentBytes: number = 100000000;
export const maxPackageAttachmentFiles: number = 500;
export interface IssueAttachmentManifest { name: string; size: number; sha256: string; }
export interface IssueAttachment { name: string; size: number; etag: string; }
export interface IssueAttachmentContent { issueKey: string; attachment: IssueAttachmentManifest; bytes: Uint8Array; }
export interface IssueFileTransport {
  read(path: string, size: number): Promise<Uint8Array>;
  write(path: string, bytes: Uint8Array): Promise<void>;
}
export interface IssueAttachmentChoice { name: string; action: 'keep' | 'add' | 'rename'; targetName: string; existingHash?: string; }
export function validateAttachmentName(name: string): void {
  if (typeof name !== 'string' || !name || name.length > 120 || name !== name.trim() || /[\x00-\x1f\\/:*?"<>|#%&{}~]/.test(name) ||
      /^\./.test(name) || /\.$/.test(name) || /^(con|prn|aux|nul|com[0-9]|lpt[0-9])(?:\.|$)/i.test(name) ||
      documentExtensions.indexOf(documentExtension(name)) < 0) {
    throw new Error('Use a safe filename of at most 120 characters with DOCX, XLSX, PPTX, PDF, TXT, PNG or JPG/JPEG extension. Scripts, executables and macro-enabled files are not supported.');
  }
}
export function validateAttachmentManifest(value: IssueAttachmentManifest): void {
  if (!value || Object.keys(value).some(key => ['name', 'size', 'sha256'].indexOf(key) < 0)) { throw new Error('Invalid issue evidence manifest.'); }
  validateAttachmentName(value.name);
  if (typeof value.size !== 'number' || value.size < 0 || value.size > maxDocumentBytes || Math.floor(value.size) !== value.size ||
      typeof value.sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(value.sha256)) { throw new Error('Issue evidence exceeds 20 MB or has an invalid size/hash.'); }
}
export function validateAttachmentSet(values: IssueAttachmentManifest[]): void {
  if (!Array.isArray(values) || values.length > maxIssueAttachmentFiles || values.reduce((total, value) => total + value.size, 0) > maxIssueAttachmentBytes) {
    throw new Error('An issue supports at most 20 supporting files / 100 MB.');
  }
  values.forEach((value, index) => {
    validateAttachmentManifest(value);
    if (values.some((other, before) => before < index && other.name.toLowerCase() === value.name.toLowerCase())) { throw new Error('Duplicate supporting filename. Rename the file explicitly.'); }
  });
}
export function attachmentManifest(name: string, bytes: Uint8Array): IssueAttachmentManifest {
  if (!(bytes instanceof Uint8Array)) { throw new Error('Invalid supporting file contents.'); }
  const result = { name, size: bytes.length, sha256: sha256(bytes) }; validateAttachmentManifest(result); return result;
}
export function verifyAttachment(value: IssueAttachmentManifest, bytes: Uint8Array): void {
  validateAttachmentManifest(value);
  if (!(bytes instanceof Uint8Array) || bytes.length !== value.size || sha256(bytes) !== value.sha256) { throw new Error('Supporting file size/SHA256 mismatch: ' + value.name); }
}
export function attachmentEntry(value: IssueAttachmentContent): string {
  if (!/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(value.issueKey)) { throw new Error('Invalid evidence issue identity.'); }
  validateAttachmentManifest(value.attachment);
  return 'issue-attachments/' + value.issueKey + '/' + sha256(value.attachment.name.toLowerCase()).slice(0, 32) + '-' +
    value.attachment.sha256 + '.' + documentExtension(value.attachment.name);
}
export function validateAttachmentImport(issueKey: string, attachments: IssueAttachmentManifest[],
  choices: IssueAttachmentChoice[], evidence?: IssueAttachmentContent[]): void {
  validateAttachmentSet(attachments);
  if ((choices || []).length !== attachments.length) { throw new Error('Resolve every supporting file before importing this issue.'); }
  const targets: string[] = [];
  attachments.forEach((attachment, index) => {
    const choice = choices[index];
    if (!choice || choice.name !== attachment.name || ['keep', 'add', 'rename'].indexOf(choice.action) < 0) {
      throw new Error('Invalid supporting file conflict resolution.');
    }
    validateAttachmentName(choice.targetName);
    if (choice.action !== 'rename' && choice.targetName !== attachment.name ||
        targets.indexOf(choice.targetName.toLowerCase()) >= 0) {
      throw new Error('Supporting target names must be distinct; changed names require Rename.');
    }
    targets.push(choice.targetName.toLowerCase());
    if (choice.action !== 'keep' && evidence !== undefined) {
      const content = evidence.filter(value => value.issueKey === issueKey && value.attachment.name === attachment.name);
      if (content.length !== 1) { throw new Error('Reload the original package to supply supporting bytes.'); }
      verifyAttachment(attachment, content[0].bytes);
    }
  });
}

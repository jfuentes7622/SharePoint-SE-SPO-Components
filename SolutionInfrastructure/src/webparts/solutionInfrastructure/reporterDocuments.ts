import * as strings from 'SolutionInfrastructureWebPartStrings';
import { sha256 } from 'js-sha256';
import { SolutionDocument, validateDocument, documentExtension } from './engine';

export interface ReporterDocumentRevision {
  solutionId: string; documentId: string; contentId: string; revision: number; releaseId: string;
  name: string; category: string; size: number; sha256: string;
}
export interface ReporterDocument extends ReporterDocumentRevision {
  itemId: number; etag: string; fileEtag: string; serverRelativeUrl: string; published: string;
}
export interface ReporterPublication {
  revision: ReporterDocumentRevision; published: string; state: 'pending' | 'shared';
  audience: { principalId: number; title: string; roleId: number }[];
}
export function parseReporterPublication(value: string): ReporterPublication {
  let publication: ReporterPublication;
  try { publication = JSON.parse(value); } catch (error) { throw new Error(strings.ReporterDocumentsInvalid); }
  if (!publication || ['pending', 'shared'].indexOf(publication.state) < 0 ||
      typeof publication.published !== 'string' || !isFinite(Date.parse(publication.published)) ||
      !Array.isArray(publication.audience) || !publication.audience.length ||
      publication.audience.some((grant, index) => !grant || !grant.title ||
        [grant.principalId, grant.roleId].some(id => typeof id !== 'number' || !isFinite(id) || id <= 0 || Math.floor(id) !== id) ||
        publication.audience.some((other, before) => before < index && other.principalId === grant.principalId)) ||
      Object.keys(publication).some(key => ['revision', 'published', 'state', 'audience'].indexOf(key) < 0)) {
    throw new Error(strings.ReporterDocumentsInvalid);
  }
  validateReporterRevision(publication.revision);
  if (Object.keys(publication.revision).some(key =>
      ['solutionId', 'documentId', 'contentId', 'revision', 'releaseId', 'name', 'category', 'size', 'sha256'].indexOf(key) < 0)) {
    throw new Error(strings.ReporterDocumentsInvalid);
  }
  return publication;
}
export function privateDocumentFilename(value: ReporterDocumentRevision): string {
  validateReporterRevision(value);
  return value.documentId + '-' + value.contentId + '.' + documentExtension(value.name);
}
export function reporterDocumentRevision(solutionId: string, releaseId: string, document: SolutionDocument): ReporterDocumentRevision {
  validateDocument(document);
  const result = { solutionId, documentId: document.id, contentId: document.contentId, revision: document.revision,
    releaseId, name: document.name, category: document.category, size: document.size, sha256: document.sha256 };
  validateReporterRevision(result); return result;
}
export function validateReporterRevision(value: ReporterDocumentRevision): void {
  if (!value || [value.solutionId, value.documentId, value.contentId].some(id => typeof id !== 'string' || !/^[a-f0-9]{32}$/.test(id)) ||
      typeof value.releaseId !== 'string' || !/^[a-f0-9]{32}$/.test(value.releaseId)) {
    throw new Error(strings.ReporterDocumentsInvalid);
  }
  validateDocument({ id: value.documentId, contentId: value.contentId, name: value.name, category: value.category, description: '',
    revision: value.revision, uploaded: '2000-01-01T00:00:00.000Z', size: value.size, sha256: value.sha256 });
}
export function reporterDocumentFilename(value: ReporterDocumentRevision): string {
  validateReporterRevision(value);
  return sha256(value.solutionId + ':' + value.documentId).slice(0, 32) + '-' + value.contentId + '.' + documentExtension(value.name);
}
export function verifyReporterBytes(value: ReporterDocumentRevision, bytes: Uint8Array): void {
  validateReporterRevision(value);
  if (!(bytes instanceof Uint8Array) || bytes.length !== value.size || sha256(bytes) !== value.sha256) {
    throw new Error(strings.ReporterDocumentsContentChanged);
  }
}

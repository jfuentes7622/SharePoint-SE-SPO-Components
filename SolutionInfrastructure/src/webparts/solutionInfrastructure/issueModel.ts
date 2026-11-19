import { SolutionDefinition, clone } from './engine';
import { IssueAttachmentManifest, validateAttachmentSet } from './issueEvidence';

export type IssueType = 'Bug' | 'Enhancement' | 'Request' | 'Risk' | 'Task';
export type IssueStatus = 'New' | 'Triaged' | 'In Progress' | 'Resolved' | 'Closed' | 'Rejected';
export const issueTypes: IssueType[] = ['Bug', 'Enhancement', 'Request', 'Risk', 'Task'];
export const issueStatuses: IssueStatus[] = ['New', 'Triaged', 'In Progress', 'Resolved', 'Closed', 'Rejected'];
export const issueSeverities: string[] = ['Critical', 'High', 'Medium', 'Low'];
export interface IssueReference { kind: 'resource' | 'page' | 'component'; id: string; label: string; }
export interface IssueRelease { id: string; label: string; sourceVersion: string; sourceOnly?: boolean; }
export interface IssueCatalog {
  id: number; etag: string; solutionId: string; name: string; releases: IssueRelease[]; references: IssueReference[];
}
export interface IssueInput {
  title: string; description: string; type: IssueType; severity: string; status: IssueStatus;
  assignedToId: number; foundIn: string; fixedIn: string; related?: IssueReference; runId: string;
}
export interface IssueRecord extends IssueInput {
  id: number; key: string; nativeGuid: string; etag: string; solutionId: string; authorId: number;
  author: string; assignedTo: string; created: string; modified: string; source?: string;
}
export interface IssueComment {
  id: number; key: string; body: string; author: string; created: string; source?: string;
}
export interface PortableIssue extends IssueInput {
  key: string; solutionId: string; author: string; assignedTo: string; created: string; modified: string;
  comments: { key: string; body: string; author: string; created: string }[];
  attachments?: IssueAttachmentManifest[];
}
export interface IssueTransfer { formatVersion: 1; solutionId: string; source: string; issues: PortableIssue[]; }
function text(value: string, label: string, max: number, required: boolean = false): void {
  if (typeof value !== 'string' || value.length > max || /[\x00-\x08\x0b\x0c\x0e-\x1f]/.test(value) || required && !value.trim()) {
    throw new Error('Invalid ' + label + ' (maximum ' + max + ' characters).');
  }
}
export function issueKey(value: string): string {
  if (typeof value !== 'string' || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value)) {
    throw new Error('Invalid immutable issue/comment identity.');
  }
  return value.toLowerCase();
}
export function closedIssue(status: IssueStatus): boolean { return status === 'Closed' || status === 'Rejected'; }
export function validateIssue(input: IssueInput): void {
  text(input.title, 'issue title', 200, true); text(input.description, 'issue description', 16000);
  if (issueTypes.indexOf(input.type) < 0 || issueStatuses.indexOf(input.status) < 0 || issueSeverities.indexOf(input.severity) < 0) {
    throw new Error('Invalid issue type, status or severity.');
  }
  if (typeof input.assignedToId !== 'number' || input.assignedToId < 0 || Math.floor(input.assignedToId) !== input.assignedToId) {
    throw new Error('Select a verified destination assignee or leave the issue unassigned.');
  }
  text(input.foundIn, 'found release', 64); text(input.fixedIn, 'fixed release', 64); text(input.runId, 'related run', 32);
  if (input.runId && !/^[a-f0-9]{32}$/.test(input.runId)) { throw new Error('Invalid run reference.'); }
  if (input.related) {
    if (['resource', 'page', 'component'].indexOf(input.related.kind) < 0) { throw new Error('Invalid related object kind.'); }
    text(input.related.id, 'related object ID', 64, true); text(input.related.label, 'related object label', 200, true);
  }
}
export function validateComment(body: string): void { text(body, 'comment', 16000, true); }
export function validateIssueTransfer(value: IssueTransfer, solutionId: string): void {
  if (!value || value.formatVersion !== 1 || value.solutionId !== solutionId || !Array.isArray(value.issues) ||
      value.issues.length > 2000 || JSON.stringify(value).length > 1000000) {
    throw new Error('Issue transfer identity/shape is invalid or exceeds 1 MB / 2,000 issues. Select a smaller reviewed export.');
  }
  text(value.source, 'source provenance', 2000, true);
  const keys: string[] = []; const comments: string[] = [];
  value.issues.forEach(issue => {
    validateIssue(issue);
    const key = issueKey(issue.key);
    if (issue.key !== key || keys.indexOf(key) >= 0 || issue.solutionId !== solutionId || issue.assignedToId !== 0) {
      throw new Error('Duplicate/cross-solution issue or non-portable destination user ID.');
    }
    keys.push(key); text(issue.author, 'source author', 1000); text(issue.assignedTo, 'source assignee', 1000);
    [issue.created, issue.modified].forEach(date => {
      if (typeof date !== 'string' || !isFinite(Date.parse(date))) { throw new Error('Invalid recorded issue timestamp.'); }
    });
    if (!Array.isArray(issue.comments)) { throw new Error('Issue comments must be an array.'); }
    if (issue.attachments !== undefined) { validateAttachmentSet(issue.attachments); }
    issue.comments.forEach(comment => {
      const commentKey = issueKey(comment.key); validateComment(comment.body); text(comment.author, 'comment author', 1000);
      if (comment.key !== commentKey || comments.indexOf(commentKey) >= 0 || !isFinite(Date.parse(comment.created))) { throw new Error('Duplicate/noncanonical comment or invalid recorded timestamp.'); }
      comments.push(commentKey);
    });
  });
}
export function publicIssueCatalog(definition: SolutionDefinition): Pick<IssueCatalog, 'solutionId' | 'name' | 'references'> {
  return { solutionId: definition.id, name: definition.name,
    references: definition.resources.map(resource => ({ kind: 'resource' as IssueReference['kind'], id: resource.id, label: resource.name }))
      .concat(definition.pages.map(page => ({ kind: 'page' as IssueReference['kind'], id: page.id, label: page.title || page.serverRelativeUrl })))
      .concat(definition.pages.reduce<IssueReference[]>((result, page) => result.concat(page.componentIds
        .filter(id => !result.some(reference => reference.id === id))
        .map(id => ({ kind: 'component' as IssueReference['kind'], id, label: id }))), [])) };
}
export function portableIssue(issue: IssueRecord, comments: IssueComment[]): PortableIssue {
  const input: IssueInput = { title: issue.title, description: issue.description, type: issue.type, severity: issue.severity,
    status: issue.status, assignedToId: 0, foundIn: issue.foundIn, fixedIn: issue.fixedIn, related: issue.related, runId: issue.runId };
  return { ...clone(input), key: issue.key, solutionId: issue.solutionId, author: issue.author, assignedTo: issue.assignedTo,
    created: issue.created, modified: issue.modified,
    comments: comments.map(comment => ({ key: comment.key, body: comment.body, author: comment.author, created: comment.created })) };
}

import { IssueCatalog, IssueInput, IssueRecord, issueKey, issueStatuses, issueTypes } from './issueModel';

export type IssueEventKind = 'submitted' | 'assigned' | 'reassigned' | 'unassigned' | 'statusChanged' | 'commented';
export interface IssueEvent {
  schemaVersion: 1; eventId: string; kind: IssueEventKind; occurredAt: string; actorId: number;
  solutionId: string; solutionName: string; issueKey: string; issueTitle: string; issueType: IssueInput['type'];
  previousAssigneeId: number; newAssigneeId: number; previousStatus: string; newStatus: string;
  commentKey: string;
}
export interface JournalEvent extends IssueEvent { issueItemId: number; issueNativeGuid: string; issueUrl: string; }
export interface JournalRecovery { confirmed: number; pending: number; warning: string; }
export const maxPendingIssueEvents: number = 32;
export const journalUpgradeMessage: string = 'Event journal upgrade required. Ask an administrator to review Initialize / Repair Issue Storage, then review tracker access including IssueEvents. Existing records remain readable.';
export const journalPartialMessage: string = 'Saved successfully, but event journal publication is pending. Use Retry Event Journal; do not submit the issue or comment again.';

export function newIssueEventId(): string {
  if (!window.crypto || !window.crypto.getRandomValues) { throw new Error('A secure browser context is required for event identities.'); }
  const bytes = new Uint8Array(16); window.crypto.getRandomValues(bytes);
  bytes[6] = (bytes[6] & 15) | 64; bytes[8] = (bytes[8] & 63) | 128;
  const hex: string[] = [];
  for (let index = 0; index < bytes.length; index++) { hex.push(('0' + bytes[index].toString(16)).slice(-2)); }
  return hex.slice(0, 4).join('') + '-' + hex.slice(4, 6).join('') + '-' + hex.slice(6, 8).join('') + '-' +
    hex.slice(8, 10).join('') + '-' + hex.slice(10).join('');
}
function integer(value: number, zero: boolean = true): boolean {
  return typeof value === 'number' && isFinite(value) && value >= (zero ? 0 : 1) && Math.floor(value) === value;
}
function bounded(value: string, maximum: number, required: boolean = false): boolean {
  return typeof value === 'string' && value.length <= maximum && !/[\x00-\x1f]/.test(value) && (!required || !!value.trim());
}
export function validateIssueEvent(event: IssueEvent): void {
  if (!event || event.schemaVersion !== 1 || issueKey(event.eventId) !== event.eventId ||
      issueKey(event.issueKey) !== event.issueKey || !integer(event.actorId, false) ||
      ['submitted', 'assigned', 'reassigned', 'unassigned', 'statusChanged', 'commented'].indexOf(event.kind) < 0 ||
      !bounded(event.occurredAt, 32, true) || !isFinite(Date.parse(event.occurredAt)) ||
      !bounded(event.solutionId, 64, true) || !bounded(event.solutionName, 255, true) || !bounded(event.issueTitle, 200, true) ||
      issueTypes.indexOf(event.issueType) < 0 ||
      !integer(event.previousAssigneeId) || !integer(event.newAssigneeId) ||
      event.previousStatus !== '' && issueStatuses.indexOf(event.previousStatus as IssueInput['status']) < 0 ||
      issueStatuses.indexOf(event.newStatus as IssueInput['status']) < 0 ||
      typeof event.commentKey !== 'string' || (event.kind === 'commented' ? issueKey(event.commentKey) !== event.commentKey : event.commentKey !== '')) {
    throw new Error('Invalid pending event identity or payload. Review native source history before recovery.');
  }
  const keys = ['schemaVersion', 'eventId', 'kind', 'occurredAt', 'actorId', 'solutionId', 'solutionName', 'issueKey',
    'issueTitle', 'issueType', 'previousAssigneeId', 'newAssigneeId', 'previousStatus', 'newStatus', 'commentKey'];
  if (Object.keys(event).some(key => keys.indexOf(key) < 0)) { throw new Error('Unexpected pending event properties.'); }
}
export function pendingIssueEvents(value: string): IssueEvent[] {
  if (value && typeof value !== 'string' || value && value.length > 48000) {
    throw new Error('Pending event data exceeds its supported size.');
  }
  const result: IssueEvent[] = JSON.parse(value || '[]');
  if (!Array.isArray(result) || result.length > maxPendingIssueEvents) { throw new Error('Pending event queue exceeds 32 entries.'); }
  result.forEach((event, index) => {
    validateIssueEvent(event);
    if (result.some((other, before) => before < index && other.eventId === event.eventId)) { throw new Error('Duplicate pending event identity.'); }
  });
  return result;
}
export function serializeIssueEvents(events: IssueEvent[]): string {
  const value = JSON.stringify(events); pendingIssueEvents(value); return value;
}
export function issueMutationEvents(catalog: IssueCatalog, input: IssueInput, actorId: number, key: string,
  previous?: IssueRecord, commentKey: string = ''): IssueEvent[] {
  const base: IssueEvent = { schemaVersion: 1, eventId: '', kind: 'submitted', occurredAt: new Date().toISOString(), actorId,
    solutionId: catalog.solutionId, solutionName: catalog.name, issueKey: key, issueTitle: input.title, issueType: input.type,
    previousAssigneeId: previous ? previous.assignedToId : 0, newAssigneeId: input.assignedToId,
    previousStatus: previous ? previous.status : '', newStatus: input.status, commentKey };
  const kinds: IssueEventKind[] = [];
  if (commentKey) { kinds.push('commented'); } else {
    if (!previous) { kinds.push('submitted'); }
    if (base.previousAssigneeId !== base.newAssigneeId) {
      kinds.push(!base.newAssigneeId ? 'unassigned' : base.previousAssigneeId ? 'reassigned' : 'assigned');
    }
    if (previous && previous.status !== input.status) { kinds.push('statusChanged'); }
  }
  return kinds.map(kind => {
    const event: IssueEvent = { ...base, eventId: newIssueEventId(), kind }; validateIssueEvent(event); return event;
  });
}
export function assertIssueOperatorChanges(canManage: boolean, input: IssueInput, previous?: IssueRecord): void {
  if (canManage) { return; }
  if (input.type === 'Task' && (!previous || previous.type !== 'Task') ||
      previous && previous.type === 'Task' && input.type !== 'Task') {
    throw new Error('Only administrators may create tasks or change the Task type.');
  }
  if (input.assignedToId !== (previous ? previous.assignedToId : 0)) {
    throw new Error('Only administrators may set or change an assignee.');
  }
}

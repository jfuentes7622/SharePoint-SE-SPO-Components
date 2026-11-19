export type ItemOperation = 'add' | 'update' | 'delete';
export interface ICompletedOperation {
  operation: ItemOperation;
  itemId: number;
  siteUrl: string;
  listName: string;
  sourceControl: string;
  sourceInstanceId: string;
  action?: string;
  values?: { [name: string]: any };
  eventId?: string;
}
export interface IOperationEventDetail extends ICompletedOperation {
  version: number;
  eventId: string;
  timestamp: string;
  waitUntil(promise: Promise<void>): void;
}
export interface IOperationResult { errors: string[]; }
export const EVENT_NAME: string;
export function validateOperation(data: ICompletedOperation): void;
export function publishOperation(target: Window, document: Document, data: ICompletedOperation): Promise<IOperationResult>;
export interface INativeOperationMessage {
  type: string;
  version: number;
  correlationId: string;
  listName: string;
  itemId: number;
  operation: ItemOperation;
}
export function matchesNativeOperation(event: MessageEvent, expected: {
  origin: string;
  source: Window;
  correlationId: string;
  listName: string;
  itemId: number;
  mode: string;
}): boolean;

export interface IFlowStep {
  id: string;
  name: string;
  operation: string;
  endpoint: string;
  authentication: string;
  enabled: boolean;
  timeoutMs: number;
  payloadJson: string;
  schemaJson?: string;
}
export function createDictionary<T>(): { [key: string]: T };
export interface IFlowContext {
  operation: string;
  siteUrl: string;
  listName: string;
  itemId: number;
  sourceControl: string;
  sourceInstanceId: string;
  action?: string;
  values: { [name: string]: any };
  inputs?: { [stepId: string]: { [name: string]: any } };
}
export interface IOperationFilter {
  sources: string[];
  instanceId: string;
  siteUrl: string;
  listName: string;
}
export interface IFlowResponse { status: number; text: string; }
export interface IFlowDependencies {
  request(step: IFlowStep, payload: any): Promise<IFlowResponse>;
  progress(name: string, index: number, count: number): void;
}
export function resolvePayload(value: any, context: any): any;
export function validateSchema(value: any, schema: any): void;
export function validateSchemaDefinition(schema: any): void;
export function matchesOperation(detail: any, filter: IOperationFilter): boolean;
export function runSequence(steps: IFlowStep[], context: IFlowContext, dependencies: IFlowDependencies): Promise<any[]>;
export interface IFlowQueue {
  enqueue(id: string, context: IFlowContext): Promise<void>;
  close(): void;
}
export function createQueue(worker: (context: IFlowContext) => Promise<void>, onError: (error: Error) => void): IFlowQueue;

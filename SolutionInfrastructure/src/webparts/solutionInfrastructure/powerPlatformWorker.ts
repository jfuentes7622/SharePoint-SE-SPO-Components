import { sha256 } from 'js-sha256';
import { newId } from './engine';
import { PowerPlatformDeployment } from './powerPlatformDeployment';
import { PowerPlatformSettings, validatePowerPlatformSettings } from './powerPlatformTargets';

export type WorkerOperation = 'DiscoverFlows' | 'DiscoverApps' | 'Prepare' | 'Capture' | 'Deploy';
export const workerOperations: WorkerOperation[] = ['DiscoverFlows', 'DiscoverApps', 'Prepare', 'Capture', 'Deploy'];
export interface WorkerResource { id: string; kind: 'flow' | 'canvasApp'; name: string; }
export interface WorkerRequest {
  formatVersion: number; id: string; solutionId: string; environmentId: string; operation: WorkerOperation;
  created: string; expires: string; resource?: WorkerResource; previousArtifactId?: string;
  deployment?: PowerPlatformDeployment; settings?: PowerPlatformSettings; contentId?: string;
}
export interface WorkerResult {
  formatVersion: number; requestId: string; requestItemId: number; requestorId: number; requestEtag: string;
  solutionId: string; environmentId: string; operation: WorkerOperation;
  status: 'Running' | 'Succeeded' | 'Failed' | 'NeedsPreparation' | 'Uncertain';
  message: string; finished: string; resources?: WorkerResource[]; complete?: boolean;
  packageEtag?: string; packageSize?: number;
}
export interface WorkerEndpoint {
  environmentId: string; host: 'SPO' | 'SE'; workerLogin: string; publisherId: string;
}
export interface WorkerPolicy {
  solutionId: string; environmentId: string; requestorId: number; operations: WorkerOperation[];
}
export function workerPackagingName(solutionId: string): string { return 'sim_' + sha256(solutionId).slice(0, 24); }
export function workerRequestKey(request: WorkerRequest): string {
  return request.operation === 'Deploy' ? 'deploy-' + request.deployment.fingerprint : request.id;
}
function assert(condition: boolean, message: string): void { if (!condition) { throw new Error(message); } }
function exact(value: Object, fields: string[]): void {
  assert(!!value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every(key => fields.indexOf(key) >= 0), 'Unexpected worker contract fields.');
}
function text(value: string, maximum: number): boolean {
  return typeof value === 'string' && value.length <= maximum && !/[\x00-\x1f]/.test(value);
}
export function validateWorkerRequest(request: WorkerRequest): void {
  exact(request, ['formatVersion', 'id', 'solutionId', 'environmentId', 'operation', 'created', 'expires', 'resource',
    'previousArtifactId', 'deployment', 'settings', 'contentId']);
  assert(request.formatVersion === 1 && /^[a-f0-9]{32}$/.test(request.id) &&
    /^[a-z0-9_-]{1,100}$/i.test(request.solutionId) && /^[a-f0-9]{32}$/.test(request.environmentId) &&
    workerOperations.indexOf(request.operation) >= 0 && typeof request.created === 'string' && typeof request.expires === 'string' &&
    isFinite(Date.parse(request.created)) && isFinite(Date.parse(request.expires)) &&
    Date.parse(request.expires) > Date.parse(request.created) && Date.parse(request.expires) - Date.parse(request.created) <= 86400000,
    'Invalid worker request identity, operation or expiry.');
  if (request.operation === 'Prepare') {
    exact(request.resource, ['id', 'kind', 'name']);
    assert(/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(request.resource.id) &&
      ['flow', 'canvasApp'].indexOf(request.resource.kind) >= 0 && text(request.resource.name, 240) && !!request.resource.name,
      'Choose a discovered cloud flow or canvas app.');
  } else { assert(!request.resource, 'Only preparation accepts a component selection.'); }
  assert(!request.previousArtifactId || request.operation === 'Capture' && /^pp-[a-f0-9]{32}$/.test(request.previousArtifactId),
    'Recapture must name an existing logical artifact.');
  if (request.operation === 'Deploy') {
    const deployment = request.deployment;
    assert(!!deployment && deployment.solutionId === request.solutionId && deployment.environment.id === request.environmentId &&
      /^[a-f0-9]{64}$/.test(deployment.fingerprint) && /^pp-[a-f0-9]{32}$/.test(deployment.artifactId) &&
      /^pp-[a-f0-9]{32}$/.test(request.contentId) && /^[a-f0-9]{64}$/.test(deployment.sha256) &&
      deployment.settingsSha256 === sha256(JSON.stringify(request.settings, undefined, 2)), 'Invalid exact-revision deployment request.');
    validatePowerPlatformSettings(request.settings);
  } else { assert(!request.deployment && !request.settings && !request.contentId, 'Unexpected deployment payload.'); }
  assert(JSON.stringify(request).length <= 60000, 'Worker request exceeds the supported size.');
}
export function newWorkerRequest(solutionId: string, environmentId: string, operation: WorkerOperation): WorkerRequest {
  const now = new Date();
  return { formatVersion: 1, id: newId(), solutionId, environmentId, operation, created: now.toISOString(),
    expires: new Date(now.getTime() + 86400000).toISOString() };
}
export function validateWorkerResult(result: WorkerResult, request: WorkerRequest, itemId: number, requestorId: number, etag: string): void {
  exact(result, ['formatVersion', 'requestId', 'requestItemId', 'requestorId', 'requestEtag', 'solutionId', 'environmentId',
    'operation', 'status', 'message', 'finished', 'resources', 'complete', 'packageEtag', 'packageSize']);
  assert(result.formatVersion === 1 && result.requestId === request.id && result.requestItemId === itemId &&
    result.requestorId === requestorId && result.requestEtag === etag && result.solutionId === request.solutionId &&
    result.environmentId === request.environmentId && result.operation === request.operation &&
    ['Running', 'Succeeded', 'Failed', 'NeedsPreparation', 'Uncertain'].indexOf(result.status) >= 0 &&
    text(result.message, 4000) && typeof result.finished === 'string' &&
    (result.status === 'Running' ? result.finished === '' : isFinite(Date.parse(result.finished))),
    'Worker result does not match the immutable submitted request.');
  if (result.resources !== undefined) {
    assert(request.operation === 'DiscoverFlows' || request.operation === 'DiscoverApps', 'Unexpected discovery output.');
    assert(Array.isArray(result.resources) && result.resources.length <= 500 && typeof result.complete === 'boolean', 'Invalid bounded discovery output.');
    result.resources.forEach((value, index) => {
      exact(value, ['id', 'kind', 'name']);
      assert(!!value && /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value.id) &&
        value.kind === (request.operation === 'DiscoverFlows' ? 'flow' : 'canvasApp') && text(value.name, 240) && !!value.name &&
        !result.resources.slice(0, index).some(other => other.id === value.id), 'Invalid or duplicate discovery item.');
    });
  }
  if (result.status === 'Succeeded' && /^Discover/.test(request.operation)) {
    assert(!!result.resources, 'Successful discovery requires an explicit inventory, including an empty array.');
  }
  if (result.packageEtag !== undefined || result.packageSize !== undefined || result.status === 'Succeeded' && request.operation === 'Capture') {
    assert(request.operation === 'Capture' && result.status === 'Succeeded' && text(result.packageEtag, 200) && !!result.packageEtag &&
      typeof result.packageSize === 'number' && result.packageSize > 0 && result.packageSize <= 20000000 &&
      Math.floor(result.packageSize) === result.packageSize, 'Invalid captured package evidence.');
  }
}

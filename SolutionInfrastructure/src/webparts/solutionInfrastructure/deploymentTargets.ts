import { Binding, DeploymentEnvironment, SolutionDefinition, clone, deploymentEnvironments, equal, validateSolution } from './engine';
import { CaptureRegistration } from './resourceCapture';
import { sha256 } from 'js-sha256';

export interface WebIdentity { url: string; siteId: string; webId: string; }
export interface TargetContext {
  id: string; solutionId: string; label: string; environment: DeploymentEnvironment;
  storage: WebIdentity; destination: WebIdentity; registry: string;
}
export interface DeploymentTarget {
  context: TargetContext;
  bindings: Binding[];
  captures: CaptureRegistration[];
  lastApplied: string;
  runId: string;
  groupMappings: { [id: string]: number };
  pagePaths: { [id: string]: string };
  lastSuccessful?: { [kind: string]: string };
  executionDraft?: SolutionDefinition;
  baseDraftEtag?: string;
  legacy?: boolean;
}
export interface TargetRegistry {
  formatVersion: number; solutionId: string; storage: WebIdentity; registry: string;
  targets: DeploymentTarget[]; defaultTargetId?: string;
}
export interface TargetReview {
  context: TargetContext; fingerprint: string; legacy: boolean;
  registryEtag: string; draftEtag: string; bindings: Binding[]; captures: CaptureRegistration[];
  runId: string; lastApplied: string; definition: SolutionDefinition;
}
export interface SharedDeploymentTarget {
  id: string; label: string; environment: DeploymentEnvironment; destination: WebIdentity;
}
export interface SharedTargetCatalog {
  formatVersion: number; storage: WebIdentity; registry: string; targets: SharedDeploymentTarget[];
}
export interface SharedTargetReview {
  target: SharedDeploymentTarget; storage: WebIdentity; registry: string; catalogEtag: string; fingerprint: string;
}
export function sharedTargetReviewFingerprint(review: SharedTargetReview): string {
  const value = clone(review); delete value.fingerprint; return sha256(JSON.stringify(value));
}
export function validateSharedTargetCatalog(value: SharedTargetCatalog, storage: WebIdentity, registry: string): void {
  const exact = (record: Object, keys: string[]): boolean => !!record && typeof record === 'object' &&
    !Array.isArray(record) && Object.keys(record).sort().join(',') === keys.sort().join(',');
  if (!exact(value, ['formatVersion', 'storage', 'registry', 'targets']) || value.formatVersion !== 1 ||
      !equal(value.storage, storage) || !exact(value.storage, ['url', 'siteId', 'webId']) || value.registry !== registry ||
      !Array.isArray(value.targets) || value.targets.length > 50) {
    throw new Error('Shared deployment target catalog identity or format is invalid.');
  }
  value.targets.forEach((target, index) => {
    if (!exact(target, ['id', 'label', 'environment', 'destination']) ||
        !exact(target.destination, ['url', 'siteId', 'webId']) || typeof target.label !== 'string' ||
        !target.label.trim() || target.label !== target.label.trim()) {
      throw new Error('Shared targets contain only a verified identity, label and environment.');
    }
    validateTargetContext({ id: target.id, label: target.label, environment: target.environment,
      destination: target.destination, storage, registry, solutionId: 'catalog' });
    if (value.targets.slice(0, index).some(other => other.id === target.id ||
        other.destination.url.toLowerCase() === target.destination.url.toLowerCase() ||
        other.destination.siteId.toLowerCase() === target.destination.siteId.toLowerCase() &&
        other.destination.webId.toLowerCase() === target.destination.webId.toLowerCase())) {
      throw new Error('Duplicate shared destination identity or conflicting environment. Existing targets cannot be reclassified.');
    }
  });
}
export function canonicalTargetUrl(value: string, origin: string): string {
  const url = new URL(value);
  if (url.origin !== origin || !/^https?:$/.test(url.protocol) || url.username || url.password || url.search || url.hash ||
      /%2f|%5c/i.test(url.pathname)) {
    throw new Error('Deployment targets must be plain HTTP(S) web URLs on the current browser origin.');
  }
  return url.href.replace(/\/$/, '');
}
export function targetFingerprint(context: TargetContext): string {
  return sha256(JSON.stringify(context));
}
export function targetReviewFingerprint(review: TargetReview): string {
  const value = clone(review); delete value.fingerprint; return sha256(JSON.stringify(value));
}
export function validateTargetContext(context: TargetContext): void {
  const guid = /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i;
  if (!context || !/^[a-f0-9]{32}$/.test(context.id) || !context.solutionId || !context.label || context.label.length > 120 ||
      deploymentEnvironments.indexOf(context.environment) < 0 || !context.registry ||
      [context.storage, context.destination].some(identity => !identity || !guid.test(identity.siteId) || !guid.test(identity.webId) ||
        canonicalTargetUrl(identity.url, window.location.origin) !== identity.url)) {
    throw new Error('Invalid verified deployment target identity.');
  }
}
export function validateTargetRegistry(value: TargetRegistry, solutionId: string, storage: WebIdentity, registry: string): void {
  if (!value || value.formatVersion !== 1 || value.solutionId !== solutionId || !equal(value.storage, storage) ||
      value.registry !== registry || !Array.isArray(value.targets) || value.targets.length > 50) {
    throw new Error('Deployment target registry identity is invalid.');
  }
  if (value.defaultTargetId !== undefined && (typeof value.defaultTargetId !== 'string' ||
      !value.targets.some(target => target && target.context && target.context.id === value.defaultTargetId))) {
    throw new Error('The default deployment target must identify a registered destination.');
  }
  value.targets.forEach((target, index) => {
    validateTargetContext(target.context);
    if (target.context.solutionId !== solutionId || !equal(target.context.storage, storage) || target.context.registry !== registry ||
        !Array.isArray(target.bindings) || !Array.isArray(target.captures) || typeof target.runId !== 'string' ||
        typeof target.lastApplied !== 'string' || !target.groupMappings || typeof target.groupMappings !== 'object' ||
        Array.isArray(target.groupMappings) || !target.pagePaths || typeof target.pagePaths !== 'object' || Array.isArray(target.pagePaths) ||
        Object.keys(target.groupMappings).some(id => typeof target.groupMappings[id] !== 'number' ||
          target.groupMappings[id] <= 0 || target.groupMappings[id] % 1 !== 0) ||
        Object.keys(target.pagePaths).some(id => typeof target.pagePaths[id] !== 'string' ||
          target.pagePaths[id].indexOf(new URL(target.context.destination.url).pathname.replace(/\/$/, '') + '/SitePages/') !== 0) ||
        value.targets.slice(0, index).some(other => other.context.id === target.context.id ||
          other.context.destination.webId.toLowerCase() === target.context.destination.webId.toLowerCase() &&
          other.context.destination.siteId.toLowerCase() === target.context.destination.siteId.toLowerCase())) {
      throw new Error('Invalid or duplicate destination-local deployment state.');
    }
    if (target.executionDraft) {
      validateSolution(target.executionDraft);
      if (target.executionDraft.id !== solutionId || typeof target.baseDraftEtag !== 'string' || !target.baseDraftEtag) {
        throw new Error('Target execution state lost its central solution/draft identity. No recovery state was discarded.');
      }
    }
  });
}
export function assertTargetContext(expected: TargetContext, actual: TargetContext): void {
  if (!expected || !actual || targetFingerprint(expected) !== targetFingerprint(actual)) {
    throw new Error('This review, stored state or recovery token belongs to another deployment target. Select that target and review again.');
  }
}

import * as JSZip from 'jszip';
import { sha256 } from 'js-sha256';
import { PowerPlatformArtifact } from './powerPlatform';
import { PowerPlatformEnvironment, PowerPlatformPairing, PowerPlatformSettings, validatePowerPlatformSettings } from './powerPlatformTargets';
import { Binding } from './engine';
import { TargetContext } from './deploymentTargets';

export interface PowerPlatformDeployment {
  formatVersion: number; solutionId: string; releaseId: string; artifactId: string; sha256: string;
  settingsSha256: string; packageFile: string; settingsFile: string; environment: PowerPlatformEnvironment;
  sharePoint: TargetContext; fingerprint: string;
}
export interface PowerPlatformReceipt {
  formatVersion: number; runId: string; solutionId: string; releaseId: string; artifactId: string;
  sha256: string; settingsSha256: string; fingerprint: string; environment: PowerPlatformEnvironment;
  started: string; finished: string; status: string; exitCode: number; error: string; logFile: string;
  runtimeVerified: boolean; sharePoint: TargetContext;
}
export function validatePowerPlatformReceipt(receipt: PowerPlatformReceipt, handoff: PowerPlatformDeployment): void {
  const allowed = ['formatVersion', 'runId', 'solutionId', 'releaseId', 'artifactId', 'sha256', 'settingsSha256', 'fingerprint',
    'environment', 'started', 'finished', 'status', 'exitCode', 'error', 'logFile', 'runtimeVerified', 'sharePoint'];
  const exact = (value: Object, fields: string[]): boolean => !!value && !Array.isArray(value) &&
    Object.keys(value).sort().join(',') === fields.sort().join(',');
  const targetIdentity = (target: TargetContext): string => target && target.storage && target.destination && JSON.stringify([
    target.id, target.solutionId, target.label, target.environment, target.registry, target.storage.url, target.storage.siteId, target.storage.webId,
    target.destination.url, target.destination.siteId, target.destination.webId]);
  if (!receipt || Object.keys(receipt).length !== allowed.length || Object.keys(receipt).some(key => allowed.indexOf(key) < 0) ||
    receipt.formatVersion !== 1 || typeof receipt.runId !== 'string' ||
    !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(receipt.runId) ||
    receipt.solutionId !== handoff.solutionId || receipt.releaseId !== handoff.releaseId || receipt.artifactId !== handoff.artifactId ||
    receipt.sha256 !== handoff.sha256 || receipt.settingsSha256 !== handoff.settingsSha256 || receipt.fingerprint !== handoff.fingerprint ||
    !receipt.environment || receipt.environment.id !== handoff.environment.id ||
    receipt.environment.tenantId !== handoff.environment.tenantId || receipt.environment.environmentId !== handoff.environment.environmentId ||
    receipt.environment.cloud !== handoff.environment.cloud || receipt.environment.dataverseUrl !== handoff.environment.dataverseUrl ||
    receipt.environment.environment !== handoff.environment.environment || receipt.environment.label !== handoff.environment.label ||
    !exact(receipt.environment, ['id', 'label', 'tenantId', 'environmentId', 'cloud', 'dataverseUrl', 'environment']) ||
    !targetIdentity(receipt.sharePoint) || targetIdentity(receipt.sharePoint) !== targetIdentity(handoff.sharePoint) ||
    !exact(receipt.sharePoint, ['id', 'solutionId', 'label', 'environment', 'storage', 'destination', 'registry']) ||
    !exact(receipt.sharePoint.storage, ['url', 'siteId', 'webId']) || !exact(receipt.sharePoint.destination, ['url', 'siteId', 'webId']) ||
    receipt.runtimeVerified !== false ||
    ['ImportSucceeded', 'ImportFailed', 'PreflightFailed'].indexOf(receipt.status) < 0 ||
    typeof receipt.started !== 'string' || typeof receipt.finished !== 'string' ||
    !isFinite(Date.parse(receipt.started)) || !isFinite(Date.parse(receipt.finished)) ||
    Date.parse(receipt.finished) < Date.parse(receipt.started) ||
    typeof receipt.error !== 'string' || receipt.error.length > 20000 || typeof receipt.logFile !== 'string' ||
    !/^deployment-output-[a-f0-9-]{36}\.log$/i.test(receipt.logFile) ||
    !(typeof receipt.exitCode === 'number' && isFinite(receipt.exitCode) && Math.floor(receipt.exitCode) === receipt.exitCode ||
      typeof receipt.exitCode === 'object' && !receipt.exitCode) ||
    receipt.status === 'ImportSucceeded' && (receipt.exitCode !== 0 || !!receipt.error) ||
    receipt.status === 'ImportFailed' && (receipt.exitCode === 0 || !receipt.error) ||
    receipt.status === 'PreflightFailed' && (typeof receipt.exitCode === 'number' || !receipt.error)) {
    throw new Error('The operator receipt does not match the retained handoff or a completed native import result.');
  }
}
export function powerPlatformDeploymentFingerprint(value: PowerPlatformDeployment): string {
  return sha256([value.solutionId, value.releaseId, value.artifactId, value.sha256, value.settingsSha256, value.environment.id,
    value.environment.tenantId, value.environment.environmentId, value.environment.dataverseUrl,
    value.sharePoint.id, value.sharePoint.destination.url].join('\n'));
}
export function powerPlatformDependencyKey(artifact: PowerPlatformArtifact, dependencyId: string): string {
  return artifact.sha256 + ':' + dependencyId;
}
export function powerPlatformDeploymentBlockers(artifact: PowerPlatformArtifact, pairing: PowerPlatformPairing,
  settings: PowerPlatformSettings, bindings: Binding[], webUrl: string): string[] {
  const blockers: string[] = [];
  artifact.components.filter(component => component.kind === 'unsupported').forEach(component =>
    blockers.push('Unsupported component: ' + component.name + '. Model-driven apps and Dataverse workloads are not deployed by this feature.'));
  artifact.dependencies.forEach(dependency => {
    const description = dependency.kind + ': ' + dependency.reference + ' (' + dependency.evidence + ')';
    if (dependency.handling === 'exclude') { blockers.push('Required dependency excluded: ' + description); return; }
    if (/unsupported|dataverse|model.?driven|custom.?form|missing-native/i.test(dependency.kind)) {
      blockers.push('Unsupported dependency requires authoring remediation: ' + description); return;
    }
    if (pairing.reviewedDependencies.indexOf(powerPlatformDependencyKey(artifact, dependency.id)) < 0) {
      blockers.push('Record a destination-local dependency review: ' + description);
    }
    if (dependency.handling === 'map' && !bindings.some(binding => binding.resourceId === dependency.resourceId)) {
      blockers.push('Map and deploy the required SharePoint resource: ' + description);
    }
    if (dependency.kind === 'sharepoint-site' && /^https?:\/\//i.test(dependency.reference) &&
      dependency.reference.replace(/\/$/, '').toLowerCase() !== webUrl.toLowerCase()) {
      blockers.push('Hard-coded source URL cannot be rewritten safely. Parameterize it in the authoring app/flow and recapture: ' + description);
    }
    if (dependency.kind === 'sharepoint-list' && /^[{]?[a-f0-9-]{36}[}]?$/i.test(dependency.reference) &&
      !bindings.some(binding => binding.listId.toLowerCase() === dependency.reference.replace(/[{}]/g, '').toLowerCase() &&
        (!dependency.resourceId || dependency.resourceId === binding.resourceId))) {
      blockers.push('Hard-coded source list ID cannot be rebound by renaming it. Use a native environment variable and recapture: ' + description);
    }
    if (/environment.?variable/i.test(dependency.kind) &&
      !settings.EnvironmentVariables.some(value => value.SchemaName === dependency.reference && !!value.Value)) {
      blockers.push('Supply the destination environment variable: ' + description);
    }
    if (/connection.?reference/i.test(dependency.kind) &&
      !settings.ConnectionReferences.some(value => value.LogicalName === dependency.reference)) {
      blockers.push('Supply the destination connection reference: ' + description);
    }
  });
  return blockers;
}
export async function exportPowerPlatformDeployment(deployment: PowerPlatformDeployment, bytes: Uint8Array,
  settings: PowerPlatformSettings): Promise<Uint8Array> {
  validatePowerPlatformSettings(settings);
  const text = JSON.stringify(settings, undefined, 2);
  if (sha256(bytes) !== deployment.sha256 || sha256(text) !== deployment.settingsSha256 ||
    powerPlatformDeploymentFingerprint(deployment) !== deployment.fingerprint) { throw new Error('Deployment handoff integrity changed. Review again.'); }
  const zip = new JSZip();
  zip.file('deployment.json', JSON.stringify(deployment, undefined, 2), { createFolders: false });
  zip.file('solution.zip', bytes, { createFolders: false });
  zip.file('deployment-settings.json', text, { createFolders: false });
  return zip.generateAsync({ type: 'uint8array', compression: 'STORE' });
}

import { sha256 } from 'js-sha256';
import { Binding, SolutionDefinition, DeploymentEnvironment, deploymentEnvironments } from './engine';

export interface PowerPlatformEnvironment {
  id: string; label: string; tenantId: string; environmentId: string; cloud: string;
  dataverseUrl: string; environment: DeploymentEnvironment;
}
export interface PowerPlatformPairing {
  id: string; sharePointTargetId: string; environmentId: string;
  settings: PowerPlatformSettings;
  resourceVariables: { schemaName: string; resourceId: string; parameter: 'site' | 'list' }[];
  reviewedDependencies: string[];
}
export interface PowerPlatformSettings {
  EnvironmentVariables: { SchemaName: string; Value: string }[];
  ConnectionReferences: { LogicalName: string; ConnectionId: string; ConnectorId: string }[];
}
export interface PowerPlatformConfiguration {
  formatVersion: number; solutionId: string; authoringEnvironmentId: string;
  setupRequired: boolean; pairings: PowerPlatformPairing[];
}
export const powerPlatformClouds: string[] = ['Commercial', 'GCC', 'GCC High', 'DoD', 'China', 'Other'];
function assert(condition: boolean, message: string): void { if (!condition) { throw new Error(message); } }
function exact(value: Object, allowed: string[]): void {
  assert(!!value && typeof value === 'object' && !Array.isArray(value) &&
    Object.keys(value).every(key => allowed.indexOf(key) >= 0), 'Unexpected Power Platform configuration fields.');
}
function text(value: string, maximum: number, empty: boolean = false): boolean {
  return typeof value === 'string' && value.length <= maximum && (empty || !!value.trim()) && !/[\u0000-\u001f]/.test(value);
}
export function powerPlatformEnvironmentId(value: PowerPlatformEnvironment): string {
  return sha256(JSON.stringify([value.cloud, value.tenantId.toLowerCase(), value.environmentId.toLowerCase()])).slice(0, 32);
}
export function normalizePowerPlatformDataverseUrl(value: string): string {
  return typeof value === 'string' ? value.trim().replace(/\/+$/, '') : value;
}
export function validatePowerPlatformEnvironments(values: PowerPlatformEnvironment[]): void {
  assert(Array.isArray(values) && values.length <= 50, 'Register at most 50 Power Platform environments.');
  values.forEach((value, index) => {
    exact(value, ['id', 'label', 'tenantId', 'environmentId', 'cloud', 'dataverseUrl', 'environment']);
    assert(text(value.label, 120) && /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(value.tenantId) &&
      value.tenantId !== '00000000-0000-0000-0000-000000000000' &&
      /^[A-Za-z0-9][A-Za-z0-9-]{0,119}$/.test(value.environmentId) &&
      powerPlatformClouds.indexOf(value.cloud) >= 0 && deploymentEnvironments.indexOf(value.environment) >= 0,
      'Provide the label, tenant GUID, environment ID, cloud and environment type.');
    const url = new URL(value.dataverseUrl);
    assert(url.protocol === 'https:' && !url.username && !url.password && !url.search && !url.hash &&
      url.pathname === '/' && value.dataverseUrl === url.origin, 'Use the plain HTTPS Dataverse origin without a trailing slash.');
    assert(value.id === powerPlatformEnvironmentId(value), 'Power Platform environment identity does not match its registration.');
    assert(!values.slice(0, index).some(other => other.id === value.id ||
      other.dataverseUrl.toLowerCase() === value.dataverseUrl.toLowerCase()), 'Duplicate Power Platform environment registration.');
  });
}
export function emptyPowerPlatformConfiguration(solutionId: string): PowerPlatformConfiguration {
  return { formatVersion: 1, solutionId, authoringEnvironmentId: '', setupRequired: true, pairings: [] };
}
export function validatePowerPlatformSettings(settings: PowerPlatformSettings): void {
  exact(settings, ['EnvironmentVariables', 'ConnectionReferences']);
  assert(Array.isArray(settings.EnvironmentVariables) && settings.EnvironmentVariables.length <= 200 &&
    Array.isArray(settings.ConnectionReferences) && settings.ConnectionReferences.length <= 100, 'Invalid deployment settings arrays.');
  settings.EnvironmentVariables.forEach((value, index) => {
    exact(value, ['SchemaName', 'Value']);
    assert(/^[A-Za-z_][A-Za-z0-9_]{0,199}$/.test(value.SchemaName) && text(value.Value, 4000, true) &&
      !settings.EnvironmentVariables.slice(0, index).some(other => other.SchemaName === value.SchemaName),
      'Environment variables require unique schema names and bounded text values.');
    assert(!/(secret|password|token|credential)/i.test(value.SchemaName) && !/[?&](sig|token|key|code)=/i.test(value.Value),
      'Do not store secrets or signed URLs in deployment settings. Configure secret references in the destination.');
  });
  settings.ConnectionReferences.forEach((value, index) => {
    exact(value, ['LogicalName', 'ConnectionId', 'ConnectorId']);
    assert(/^[A-Za-z_][A-Za-z0-9_]{0,199}$/.test(value.LogicalName) && text(value.ConnectionId, 500) &&
      /^\/providers\/Microsoft\.PowerApps\/apis\/[A-Za-z0-9_-]+$/.test(value.ConnectorId) &&
      !settings.ConnectionReferences.slice(0, index).some(other => other.LogicalName === value.LogicalName),
      'Connection references require unique logical names, destination connection IDs and connector IDs.');
  });
}
export function validatePowerPlatformConfiguration(value: PowerPlatformConfiguration, solutionId: string): void {
  exact(value, ['formatVersion', 'solutionId', 'authoringEnvironmentId', 'setupRequired', 'pairings']);
  assert(value.formatVersion === 1 && value.solutionId === solutionId && typeof value.setupRequired === 'boolean' &&
    text(value.authoringEnvironmentId, 32, true) && (!value.authoringEnvironmentId || /^[a-f0-9]{32}$/.test(value.authoringEnvironmentId)) &&
    Array.isArray(value.pairings) && value.pairings.length <= 50, 'Invalid solution-local Power Platform configuration.');
  value.pairings.forEach((pairing, index) => {
    exact(pairing, ['id', 'sharePointTargetId', 'environmentId', 'settings', 'resourceVariables', 'reviewedDependencies']);
    assert(/^[a-f0-9]{32}$/.test(pairing.id) && /^[a-f0-9]{32}$/.test(pairing.sharePointTargetId) &&
      /^[a-f0-9]{32}$/.test(pairing.environmentId) && !value.pairings.slice(0, index).some(other =>
        other.id === pairing.id || other.sharePointTargetId === pairing.sharePointTargetId && other.environmentId === pairing.environmentId),
      'Deployment pairings need distinct local identities and explicitly registered destinations.');
    validatePowerPlatformSettings(pairing.settings);
    assert(Array.isArray(pairing.resourceVariables) && pairing.resourceVariables.length <= 100 &&
      Array.isArray(pairing.reviewedDependencies) && pairing.reviewedDependencies.length <= 2000 &&
      pairing.reviewedDependencies.every(id => text(id, 200)), 'Invalid resource variable mappings or dependency review.');
    pairing.resourceVariables.forEach((mapping, mappingIndex) => {
      exact(mapping, ['schemaName', 'resourceId', 'parameter']);
      assert(/^[A-Za-z_][A-Za-z0-9_]{0,199}$/.test(mapping.schemaName) && text(mapping.resourceId, 100) &&
        ['site', 'list'].indexOf(mapping.parameter) >= 0 &&
        !pairing.resourceVariables.slice(0, mappingIndex).some(other => other.schemaName === mapping.schemaName) &&
        !pairing.settings.EnvironmentVariables.some(other => other.SchemaName === mapping.schemaName),
        'Each resource variable needs one site/list mapping and cannot also have a literal value.');
    });
  });
}
export function resolvedPowerPlatformSettings(pairing: PowerPlatformPairing, solution: SolutionDefinition,
  bindings: Binding[], webUrl: string): PowerPlatformSettings {
  validatePowerPlatformSettings(pairing.settings);
  const result: PowerPlatformSettings = JSON.parse(JSON.stringify(pairing.settings));
  pairing.resourceVariables.forEach(mapping => {
    const resource = solution.resources.filter(value => value.id === mapping.resourceId)[0];
    const binding = bindings.filter(value => value.resourceId === mapping.resourceId)[0];
    assert(!!resource && !!binding && /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(binding.listId) &&
      binding.listId !== '00000000-0000-0000-0000-000000000000',
      'Deploy and verify the SharePoint resource before resolving ' + mapping.schemaName + '.');
    result.EnvironmentVariables.push({ SchemaName: mapping.schemaName, Value: mapping.parameter === 'site' ? webUrl : binding.listId });
  });
  validatePowerPlatformSettings(result);
  return result;
}

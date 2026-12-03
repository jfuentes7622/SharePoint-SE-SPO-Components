import { ManagedColumnPolicy, ManagedColumn, SolutionDefinition, blankResource, clone, validateResource, isManagedColumnId, fieldInternalNameIssue } from './engine';
import { sha256 } from 'js-sha256';

export function emptyManagedColumnPolicy(): ManagedColumnPolicy { return { formatVersion: 1, revision: 0, columns: [] }; }
function check(value: boolean, message: string): void { if (!value) { throw new Error('Managed Columns: ' + message); } }
function properties(value: Object, allowed: string[]): void {
  check(!!value && typeof value === 'object' && !Array.isArray(value), 'Invalid configuration object.');
  check(Object.keys(value).every(key => allowed.indexOf(key) >= 0), 'Unsupported configuration property.');
}
export function validateManagedColumnPolicy(value: ManagedColumnPolicy): void {
  properties(value, ['formatVersion', 'revision', 'columns']);
  check(value.formatVersion === 1 && typeof value.revision === 'number' && value.revision >= 0 &&
    value.revision <= 2147483647 && Math.floor(value.revision) === value.revision, 'Invalid policy version.');
  check(Array.isArray(value.columns) && value.columns.length <= 30, 'At most 30 managed columns are supported.');
  const ids: string[] = []; const names: string[] = [];
  value.columns.forEach(column => {
    properties(column, ['field', 'appliesTo', 'source', 'site', 'retired']);
    check(['list', 'library', 'both'].indexOf(column.appliesTo) >= 0 && ['local', 'site'].indexOf(column.source) >= 0,
      'Invalid resource scope or source.');
    check(column.retired === undefined || typeof column.retired === 'boolean', 'Invalid retirement setting.');
    check(!!column.field && isManagedColumnId(column.field.id), 'Column identity is invalid.');
    check(column.field.type !== 'Lookup', 'Global lookup columns require solution-specific dependencies and are not supported.');
    if (column.source === 'local') {
      check(fieldInternalNameIssue(column.field.internalName) === '', 'New column internal names must start with a letter and use at most 32 letters, digits or underscores.');
    }
    const resource = blankResource(); resource.fields = [clone(column.field)]; resource.views = [];
    validateResource(resource);
    check(ids.indexOf(column.field.id) < 0 && names.indexOf(column.field.internalName.toLowerCase()) < 0, 'Duplicate column identity or internal name.');
    ids.push(column.field.id); names.push(column.field.internalName.toLowerCase());
    if (column.source === 'site') {
      properties(column.site, ['webUrl', 'fieldId']);
      check(typeof column.site.fieldId === 'string' && /^[a-f0-9]{8}(-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(column.site.fieldId), 'Invalid site column GUID.');
      const url = new URL(column.site.webUrl);
      check(/^https?:$/.test(url.protocol) && !url.username && !url.password && !url.search && !url.hash, 'Invalid reference web.');
    } else { check(column.site === undefined, 'Local columns cannot claim a site column identity.'); }
  });
}
export function managedPolicyFingerprint(policy: ManagedColumnPolicy): string {
  validateManagedColumnPolicy(policy); return sha256(JSON.stringify(policy));
}
export function applicableManagedColumns(policy: ManagedColumnPolicy, kind: string): ManagedColumn[] {
  return policy.columns.filter(column => !column.retired && (kind === 'both' || column.appliesTo === 'both' || column.appliesTo === kind));
}
export function managedColumnDefinition(solution: SolutionDefinition, policy: ManagedColumnPolicy): SolutionDefinition {
  validateManagedColumnPolicy(policy);
  const result = clone(solution);
  result.resources.forEach(resource => {
    check(!resource.fields.some(field => isManagedColumnId(field.id)), 'Reserved policy columns cannot be authored or imported as ordinary solution columns.');
    applicableManagedColumns(policy, resource.kind).forEach(column => {
      check(!resource.fields.some(field => field.internalName.toLowerCase() === column.field.internalName.toLowerCase()),
        resource.name + '/' + column.field.internalName + ' conflicts with an ordinary solution column. Resolve the ownership conflict before applying.');
      resource.fields.push(clone(column.field));
    });
    validateResource(resource);
  });
  return result;
}
export function withoutManagedColumns(solution: SolutionDefinition): SolutionDefinition {
  const result = clone(solution);
  result.resources.forEach(resource => resource.fields = resource.fields.filter(field => !isManagedColumnId(field.id)));
  return result;
}

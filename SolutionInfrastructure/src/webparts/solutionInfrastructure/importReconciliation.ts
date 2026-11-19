import { SolutionDefinition, equal } from './engine';

export interface ImportIdentityChange {
  kind: string; id: string; name: string; state: 'Retained' | 'Changed' | 'New' | 'Removed';
}
interface LogicalItem { kind: string; id: string; name: string; value: Object; }
function items(solution: SolutionDefinition): LogicalItem[] {
  const result: LogicalItem[] = [];
  const add = (kind: string, id: string, name: string, value: Object): void => { result.push({ kind, id, name, value }); };
  solution.resources.forEach(resource => {
    add(resource.kind, resource.id, resource.name, resource);
    resource.fields.forEach(field => add('field', resource.id + '/' + field.id, resource.name + ' / ' + field.title, field));
    resource.views.forEach(view => add('view', resource.id + '/' + view.id, resource.name + ' / ' + view.title, view));
  });
  solution.pages.forEach(page => add('page', page.id, page.title, page));
  (solution.documents || []).forEach(document => add(document.asset ? 'asset' : 'document', document.id, document.name, document));
  (solution.dataSets || []).forEach(data => add('data', data.id, data.name, data));
  (solution.powerPlatform || []).forEach(artifact => add('Power Platform', artifact.id, artifact.name, artifact));
  if (solution.security) {
    solution.security.groups.forEach(group => add('group', group.id, group.name, group));
    solution.security.profiles.forEach(profile => add('permission profile', profile.id, profile.name, profile));
  }
  return result;
}
export function importIdentityChanges(next: SolutionDefinition, previous?: SolutionDefinition): ImportIdentityChange[] {
  const before = previous ? items(previous) : [];
  const after = items(next);
  const result: ImportIdentityChange[] = after.map((item): ImportIdentityChange => {
    const old = before.filter(candidate => candidate.kind === item.kind && candidate.id === item.id)[0];
    return { kind: item.kind, id: item.id, name: item.name, state: !old ? 'New' : equal(old.value, item.value) ? 'Retained' : 'Changed' };
  });
  before.filter(item => !after.some(candidate => candidate.kind === item.kind && candidate.id === item.id)).forEach(item => {
    result.push({ kind: item.kind, id: item.id, name: item.name, state: 'Removed' });
  });
  return result;
}

import { SolutionDefinition, Binding, LiveResource } from './engine';
import { IssueTransfer, validateIssueTransfer } from './issueModel';
export const deploymentKinds: ReadonlyArray<string> = ['Infrastructure', 'Data', 'Pages', 'Assets'];
export interface EnvironmentObservation {
  formatVersion: 1; solutionId: string; releaseId: string; source: string; environment: string; captured: string; coverage: string;
  resources: { [id: string]: Object };
}
export interface HistoricalDeployment { sourceRunId: string; releaseId: string; target: string; environment: string; started: string; finished: string; status: string; kind: string; }
export interface OperationsPackage { formatVersion: 1; issues?: IssueTransfer; observation?: EnvironmentObservation; history?: HistoricalDeployment[]; }
export function validateObservation(value: EnvironmentObservation, solutionId: string): void {
  if (!value || value.formatVersion !== 1 || value.solutionId !== solutionId || typeof value.releaseId !== 'string' ||
      typeof value.source !== 'string' || !value.source || value.source.length > 2000 ||
      typeof value.environment !== 'string' || value.environment.length > 100 || typeof value.captured !== 'string' || !isFinite(Date.parse(value.captured)) ||
      value.coverage !== 'managed-schema-v1' || !value.resources || Array.isArray(value.resources) ||
      typeof value.resources !== 'object' || Object.keys(value.resources).length > 100 || JSON.stringify(value).length > 1000000 ||
      Object.keys(value).some(key => ['formatVersion', 'solutionId', 'releaseId', 'source', 'environment', 'captured', 'coverage', 'resources'].indexOf(key) < 0)) {
    throw new Error('Invalid environment observation identity, coverage or size. Imported observations are reported source evidence, not live inspection.');
  }
  Object.keys(value.resources).forEach(key => {
    if (!/^[a-z0-9_-]{1,64}$/i.test(key) || !value.resources[key] || typeof value.resources[key] !== 'object' || Array.isArray(value.resources[key])) {
      throw new Error('Invalid observation resource shape.');
    }
  });
}
export function validateOperations(value: OperationsPackage, solutionId: string): void {
  if (!value || value.formatVersion !== 1 || Object.keys(value).some(key => ['formatVersion', 'issues', 'observation', 'history'].indexOf(key) < 0) ||
      !value.issues && !value.observation && !value.history || JSON.stringify(value).length > 2000000) { throw new Error('Unsupported/empty operations package or 2 MB metadata limit exceeded.'); }
  if (value.issues) { validateIssueTransfer(value.issues, solutionId); }
  if (value.observation) { validateObservation(value.observation, solutionId); }
  if (value.history) {
    if (!Array.isArray(value.history) || value.history.length > 2000) { throw new Error('Invalid source deployment history.'); }
    value.history.forEach(run => {
      const fields: (keyof HistoricalDeployment)[] = ['sourceRunId', 'releaseId', 'target', 'environment', 'started', 'finished', 'status', 'kind'];
      if (!run || Object.keys(run).length !== 8 || fields
        .some(key => typeof run[key] !== 'string' || run[key].length > 2000) ||
        !/^[a-f0-9]{32}$/.test(run.sourceRunId) || !isFinite(Date.parse(run.started)) || run.finished && !isFinite(Date.parse(run.finished))) {
        throw new Error('Invalid recorded source deployment identity/timestamps.');
      }
    });
  }
}
export function observeEnvironment(solution: SolutionDefinition, bindings: Binding[], live: LiveResource[], source: string, environment: string): EnvironmentObservation {
  const resources: { [id: string]: Object } = {};
  solution.resources.forEach(resource => {
    const binding = bindings.filter(value => value.resourceId === resource.id)[0];
    const actual = binding && live.filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
    if (!actual) { resources[resource.id] = { status: 'Missing' }; return; }
    const logicalName = (name: string): string => {
      const field = resource.fields.filter(value => value.internalName.toLowerCase() === name.toLowerCase() ||
        binding.fields[value.id] && binding.fields[value.id].name.toLowerCase() === name.toLowerCase())[0];
      return field ? field.id : name;
    };
    const fields: { [id: string]: Object } = {};
    resource.fields.forEach(field => {
      const managed = binding.fields[field.id];
      const found = managed && actual.fields.filter(value => value.id.toLowerCase() === managed.id.toLowerCase())[0];
      const lookup = found && found.lookupList ? bindings.filter(value => value.listId.toLowerCase() === found.lookupList.replace(/[{}]/g, '').toLowerCase())[0] : undefined;
      fields[field.id] = !found ? { status: 'Missing' } : { status: 'Present', title: found.title, type: found.type,
        description: found.description || '', required: found.required, indexed: found.indexed, unique: !!found.enforceUniqueValues,
        choices: found.choices, defaultValue: found.defaultValue || '', lookup: lookup ? lookup.resourceId : found.lookupList ? 'unmanaged-target' : '',
        lookupField: found.lookupField || '', dateTimeFormat: found.dateTimeFormat || '', userSelectionMode: found.userSelectionMode || '', noteTextMode: found.noteTextMode || '' };
    });
    const views: { [id: string]: Object } = {};
    resource.views.forEach(view => {
      const managed = binding.views[view.id]; const found = managed && actual.views.filter(value => value.id.toLowerCase() === managed.id.toLowerCase())[0];
      if (!found) { views[view.id] = { status: 'Missing' }; return; }
      const parsed = new DOMParser().parseFromString('<Query>' + found.query + '</Query>', 'text/xml');
      if (parsed.getElementsByTagName('parsererror').length) { throw new Error('Cannot normalize the live view query: ' + view.title); }
      const refs = parsed.getElementsByTagName('FieldRef');
      for (let index = 0; index < refs.length; index++) {
        const name = refs[index].getAttribute('Name');
        if (name) { refs[index].setAttribute('Name', logicalName(name)); }
        const id = refs[index].getAttribute('ID');
        if (id) {
          const field = actual.fields.filter(value => value.id.toLowerCase() === id.replace(/[{}]/g, '').toLowerCase())[0];
          if (field) { refs[index].removeAttribute('ID'); refs[index].setAttribute('Name', logicalName(field.internalName)); } else {
            throw new Error('Unresolved physical field reference in live view: ' + view.title);
          }
        }
      }
      views[view.id] = { status: 'Present', title: found.title, rowLimit: found.rowLimit, fields: found.fields.map(logicalName),
        query: new XMLSerializer().serializeToString(parsed).replace(/>\s+</g, '><') };
    });
    resources[resource.id] = { status: 'Present', kind: actual.kind, title: actual.title, description: actual.description, versioning: actual.versioning, fields, views };
  });
  const result: EnvironmentObservation = { formatVersion: 1, solutionId: solution.id, releaseId: solution.releaseId, source, environment: environment || 'Unconfigured',
    captured: new Date().toISOString(), coverage: 'managed-schema-v1', resources };
  validateObservation(result, solution.id); return result;
}

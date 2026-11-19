import {
  SolutionDefinition, FieldDefinition, LiveField, Binding, ColumnReplacement, DataValue, Plan, PlanIssue, Operation,
  blankField, clone, fieldTypes, fieldInternalNameIssue, renameDraftFieldReferences, validateSolution, ColumnRecreation
} from './engine';
import { DataImportDateOptions, importDataDate } from './dataEngine';

export interface CompareRow { key: string; label: string; operations: Operation[]; issues: PlanIssue[]; }
export interface ColumnCopyRow { itemId: number; etag: string; source: DataValue; before?: DataValue; value?: DataValue; error: string; }
export interface ColumnCopyReview {
  targetScope?: string;
  target: string; solution: SolutionDefinition; replacement: ColumnReplacement; source: LiveField; field: FieldDefinition;
  listId: string; sourceGuid: string; targetGuid: string; rows: ColumnCopyRow[]; blockers: string[]; dependencies: string[]; fingerprint: string;
  destination?: LiveField;
}
export interface ColumnRecreationReview {
  targetScope?: string;
  target: string; solution: SolutionDefinition; recreation: ColumnRecreation; field: FieldDefinition;
  listId: string; itemCount: number; dataLossAvailable: boolean; restoringViews: boolean; blockers: string[]; dependencies: string[]; fingerprint: string;
}

export function compareRows(plan: Plan): CompareRow[] {
  const rows: CompareRow[] = [];
  const row = (resourceId: string, objectId: string, kind: string, label: string): CompareRow => {
    const key = kind + ':' + resourceId + ':' + objectId;
    let existing = rows.filter(value => value.key === key)[0];
    if (!existing) { existing = { key, label, operations: [], issues: [] }; rows.push(existing); }
    return existing;
  };
  plan.operations.forEach(op => {
    const kind = /BuiltIn/.test(op.action) ? 'builtIn' : /Field/.test(op.action) ? 'field' : /View/.test(op.action) ? 'view' : 'resource';
    row(op.resourceId, op.objectId, kind, op.label).operations.push(op);
  });
  (plan.issues || []).forEach(issue => {
    const existing = row(issue.resourceId, issue.objectId, issue.kind, issue.label);
    existing.issues.push(issue);
  });
  plan.blockers.filter(message => !(plan.issues || []).some(issue => issue.message === message)).forEach((message, index) => {
    const issue: PlanIssue = { key: 'global:' + index, resourceId: '', objectId: String(index), kind: 'global',
      code: 'review', label: message, message };
    row('', issue.objectId, 'global', message).issues.push(issue);
  });
  return rows;
}

export function siteColumn(actual: LiveField, id: string, bindings: Binding[]): FieldDefinition {
  if (!actual || actual.protected || fieldTypes.indexOf(actual.type as FieldDefinition['type']) < 0 ||
      typeof actual.enforceUniqueValues !== 'boolean') {
    throw new Error('The site column is protected, unsupported or its uniqueness metadata is unreadable. Review its metadata before resolving.');
  }
  const field = blankField();
  field.id = id; field.internalName = actual.internalName; field.title = actual.title; field.description = actual.description || '';
  field.type = actual.type as FieldDefinition['type']; field.required = actual.required; field.indexed = actual.indexed;
  field.enforceUniqueValues = actual.enforceUniqueValues; field.choices = actual.choices.slice(); field.defaultValue = actual.defaultValue || '';
  field.dateTimeFormat = actual.dateTimeFormat; field.userSelectionMode = actual.userSelectionMode; field.noteTextMode = actual.noteTextMode;
  if (field.type === 'Lookup') {
    const target = bindings.filter(binding => binding.listId.toLowerCase() === actual.lookupList.replace(/[{}]/g, '').toLowerCase())[0];
    if (!target) { throw new Error('The existing lookup targets a list not registered in this solution. Register that resource before keeping this definition.'); }
    field.lookupResourceId = target.resourceId; field.lookupField = actual.lookupField;
  }
  return field;
}

export function keepSiteColumn(solution: SolutionDefinition, resourceId: string, fieldId: string, actual: LiveField, bindings: Binding[]): SolutionDefinition {
  const next = clone(solution);
  const resource = next.resources.filter(value => value.id === resourceId)[0];
  const index = resource && resource.fields.map(field => field.id).indexOf(fieldId);
  if (!resource || index < 0) { throw new Error('This column is no longer in the draft. Compare again.'); }
  const before = resource.fields[index].internalName;
  resource.fields[index] = siteColumn(actual, fieldId, bindings);
  const error = renameDraftFieldReferences(next, resource, before, actual.internalName);
  if (error) { throw new Error(error); }
  validateSolution(next);
  return next;
}

export function replacementGuid(id: string): string {
  if (!/^[a-f0-9]{32}$/.test(id)) { throw new Error('Replacement column identity must be a new 32-character ID.'); }
  return id.slice(0, 8) + '-' + id.slice(8, 12) + '-' + id.slice(12, 16) + '-' + id.slice(16, 20) + '-' + id.slice(20);
}

export function replacementDraft(solution: SolutionDefinition, replacement: ColumnReplacement, name: string, source: LiveField, bindings: Binding[]): SolutionDefinition {
  const next = clone(solution);
  const resource = next.resources.filter(value => value.id === replacement.resourceId)[0];
  const field = resource && resource.fields.filter(value => value.id === replacement.sourceFieldId)[0];
  if (!field || fieldInternalNameIssue(name) || resource.fields.some(value => value.internalName.toLowerCase() === name.toLowerCase())) {
    throw new Error('Choose a new, distinct internal name: 1 to 32 letters, digits or underscores, starting with a letter.');
  }
  replacementGuid(replacement.targetFieldId);
  const target = clone(field); target.id = replacement.targetFieldId; target.internalName = name;
  const retained = siteColumn(source, field.id, bindings);
  retained.required = false; retained.enforceUniqueValues = false;
  resource.fields[resource.fields.indexOf(field)] = retained;
  resource.fields.push(target);
  const error = renameDraftFieldReferences(next, resource, field.internalName, name);
  if (error) { throw new Error(error); }
  (next.dataSets || []).filter(dataset => dataset.resourceId === resource.id).forEach(dataset => {
    if (dataset.keyFieldId === field.id) { dataset.keyFieldId = target.id; }
    if (dataset.lookupDataSets[field.id]) {
      dataset.lookupDataSets[target.id] = dataset.lookupDataSets[field.id]; delete dataset.lookupDataSets[field.id];
    }
    dataset.rows.forEach(row => {
      if (Object.prototype.hasOwnProperty.call(row.values, field.id)) { row.values[target.id] = row.values[field.id]; delete row.values[field.id]; }
    });
  });
  next.columnReplacements = (next.columnReplacements || []).concat([clone(replacement)]);
  next.releaseId = '';
  validateSolution(next);
  return next;
}

export function columnValueKey(value: DataValue): string { return JSON.stringify(value); }

export function convertedColumnValue(value: DataValue, field: FieldDefinition, dates: DataImportDateOptions, explicit: boolean = false): DataValue {
  if (typeof value === 'object' && !value) {
    if (field.required || field.enforceUniqueValues || field.type === 'Boolean') { throw new Error('A nonempty value is required; supply an explicit mapping.'); }
    return value;
  }
  if (explicit && typeof value === 'string') {
    if (field.type === 'MultiChoice') { value = value ? value.split(';') : []; }
    if (field.type === 'URL') { value = { url: value as string, description: '' }; }
  }
  if (field.type === 'Text' || field.type === 'Note' || field.type === 'Choice') {
    if (typeof value === 'number' || typeof value === 'boolean') { value = String(value); }
    if (typeof value !== 'string' || value.length > (field.type === 'Note' ? 100000 : 255) || field.required && !value.trim()) {
      throw new Error('Supply text within the destination length/required limits.');
    }
    if (field.type === 'Choice' && value !== '' && field.choices.indexOf(value) < 0) { throw new Error('Choose an existing destination choice or edit the draft choices before resolving.'); }
  } else if (field.type === 'Number' || field.type === 'Currency') {
    if (typeof value === 'string' && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value)) { value = Number(value); }
    if (typeof value !== 'number' || !isFinite(value)) { throw new Error('Supply a finite number. Empty strings are not zero.'); }
  } else if (field.type === 'Boolean') {
    if (typeof value === 'string' && /^(true|false)$/i.test(value)) { value = value.toLowerCase() === 'true'; }
    if (typeof value !== 'boolean') { throw new Error('Supply true or false.'); }
  } else if (field.type === 'DateTime') {
    if (typeof value !== 'string') { throw new Error('Supply a date value.'); }
    value = importDataDate(value, dates);
  } else if (field.type === 'MultiChoice') {
    if (typeof value === 'string' && field.choices.indexOf(value) >= 0) { value = [value]; }
    const selections = value as string[];
    if (!Array.isArray(selections) || selections.length > 100 || selections.some(choice => typeof choice !== 'string' ||
        field.choices.indexOf(choice) < 0) || selections.some((choice, index) => selections.indexOf(choice) !== index) || field.required && !selections.length) {
      throw new Error('Supply valid, distinct destination choices; separate an explicit mapping with semicolons.');
    }
  } else if (field.type === 'URL') {
    const link = value as { url: string; description: string };
    if (!link || typeof link.url !== 'string' || !/^(?:https?:\/\/|\/(?!\/))/i.test(link.url) || link.url.length > 2000 ||
        typeof link.description !== 'string' || link.description.length > 255) { throw new Error('Supply an HTTP(S) or server-relative URL.'); }
  } else if (field.type === 'Lookup' || field.type === 'User') {
    if (explicit || typeof value !== 'number' || value <= 0 || Math.floor(value) !== value) {
      throw new Error('Only compatible existing site-local IDs may be copied; arbitrary ID mappings are not permitted.');
    }
  } else { throw new Error('Unsupported conversion.'); }
  if (field.enforceUniqueValues && (value === '' || Array.isArray(value))) { throw new Error('The destination unique column needs a nonempty scalar value.'); }
  return value;
}

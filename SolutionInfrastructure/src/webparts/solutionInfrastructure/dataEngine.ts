import {
  SolutionDefinition, DataSetDefinition, DataRow, DataValue, DeploymentEnvironment, FieldDefinition,
  dataFields, dataKey, newId, clone, validateDataSets, validateResource, DataRowFile
} from './engine';
import { compileExpression, evaluateExpression } from '../../../../scripts/generated-values';

export interface DataOperation {
  file?: { path: string; sha256: string; etag: string };
  datasetId: string; rowId: string; key: string; label: string; listId: string; itemId: number; etag: string;
  action: 'Create' | 'Update' | 'Skip'; values: { [fieldId: string]: DataValue };
  before: { [fieldId: string]: DataValue };
}
export interface DataDeploymentPlan {
  targetScope?: string;
  target: string; environment: DeploymentEnvironment; solution: SolutionDefinition; operations: DataOperation[];
  excluded: string[]; blockers: string[]; productionSamples: boolean; fingerprint: string;
}
export function dataDeploymentRequiresName(plan: DataDeploymentPlan): boolean {
  return plan.operations.some(operation => operation.action === 'Update' && Object.keys(operation.values).some(id => {
    const before = operation.before[id];
    if (before === undefined || before === '' || typeof before === 'object' && (!before || Array.isArray(before) && !before.length)) { return false; }
    const dataset = plan.solution.dataSets.filter(value => value.id === operation.datasetId)[0];
    const resource = dataset && plan.solution.resources.filter(value => value.id === dataset.resourceId)[0];
    const field = resource && dataFields(resource).filter(value => value.id === id)[0];
    return !field || field.type === 'Lookup' || normalizedDataValue(before, field) !== normalizedDataValue(operation.values[id], field);
  }));
}
export interface DataCandidate { id: number; title: string; key: string; }
export interface DataImportFile { path: string; size: number; bytes?: Uint8Array; read?: () => Promise<Uint8Array>; }
export interface DataImportSource { columns: string[]; rows: { [name: string]: DataValue }[]; csv: boolean; files?: DataImportFile[]; }
export interface DataColumnMapping { fieldId: string; mode: 'column' | 'ignore' | 'static' | 'expression'; column: string; value: string; expression?: string; }
export interface DataImportDateOptions { order: 'auto' | 'mdy' | 'dmy'; timezone: 'local' | 'utc'; }
export interface DataChoiceIssue { fieldId: string; value: string; rows: number[]; }
export interface DataChoiceResolution { fieldId: string; value: string; mode: 'map' | 'add' | 'ignore'; target: string; }
export interface DataImportReview {
  solution: SolutionDefinition; rows: DataRow[]; additions: { fieldId: string; value: string }[];
}

export function importDataDate(source: string, options: DataImportDateOptions = { order: 'auto', timezone: 'local' }): string {
  if (['auto', 'mdy', 'dmy'].indexOf(options.order) < 0 || ['local', 'utc'].indexOf(options.timezone) < 0) {
    throw new Error('Choose a valid date order and timezone for this import.');
  }
  const text = source.trim();
  const yearFirst = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[Tt\s]+(.+))?$/.exec(text);
  const yearLast = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:[Tt\s]+(.+))?$/.exec(text);
  if (!yearFirst && !yearLast) { throw new Error('Unrecognized date. Use a calendar date such as 1/15/2027 or 2027-01-15, optionally followed by a time, or an ISO timestamp.'); }
  let year: number; let month: number; let day: number;
  const match = yearFirst || yearLast;
  if (yearFirst) { year = Number(match[1]); month = Number(match[2]); day = Number(match[3]); } else {
    const first = Number(match[1]); const secondPart = Number(match[2]); year = Number(match[3]);
    if (options.order === 'auto' && first >= 1 && first <= 12 && secondPart >= 1 && secondPart <= 12 && first !== secondPart) {
      throw new Error('Ambiguous numeric date. Choose Month / Day / Year or Day / Month / Year in Date Order; the file does not need to be rewritten.');
    }
    const dayFirst = options.order === 'dmy' || options.order === 'auto' && first > 12;
    month = dayFirst ? secondPart : first; day = dayFirst ? first : secondPart;
  }
  const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
  const days = [31, leap ? 29 : 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31];
  if (year < 1 || month < 1 || month > 12 || day < 1 || day > days[month - 1]) {
    throw new Error('Invalid calendar date for the selected date order. Check the day, month and leap year.');
  }
  let hour = 0; let minute = 0; let second = 0; let millisecond = 0; let offset: string;
  if (match[4]) {
    const clock = /^(\d{1,2})(?::(\d{2}))?(?::(\d{2})(?:\.(\d{1,7}))?)?\s*(AM|PM)?\s*(Z|[+-]\d{2}:?\d{2})?$/i.exec(match[4]);
    if (!clock) { throw new Error('Unrecognized time. Use a 12/24-hour time, optionally including seconds and a UTC offset.'); }
    hour = Number(clock[1]); minute = Number(clock[2] || 0); second = Number(clock[3] || 0);
    millisecond = Number(((clock[4] || '') + '000').slice(0, 3)); offset = clock[6];
    if (minute > 59 || second > 59 || hour > (clock[5] ? 12 : 23) || clock[5] && hour < 1) { throw new Error('Invalid time of day.'); }
    if (clock[5]) { hour = hour % 12 + (clock[5].toUpperCase() === 'PM' ? 12 : 0); }
  }
  const date = new Date(0);
  if (offset || options.timezone === 'utc') {
    date.setUTCFullYear(year, month - 1, day); date.setUTCHours(hour, minute, second, millisecond);
    if (offset && offset.toUpperCase() !== 'Z') {
      const digits = offset.slice(1).replace(':', ''); const hours = Number(digits.slice(0, 2)); const minutes = Number(digits.slice(2));
      if (hours > 14 || minutes > 59 || hours === 14 && minutes !== 0) { throw new Error('Invalid UTC offset.'); }
      date.setTime(date.getTime() - (offset.charAt(0) === '+' ? 1 : -1) * (hours * 60 + minutes) * 60000);
    }
  } else {
    date.setFullYear(year, month - 1, day); date.setHours(hour, minute, second, millisecond);
    const matchesLocal = (candidate: Date): boolean => candidate.getFullYear() === year && candidate.getMonth() === month - 1 &&
      candidate.getDate() === day && candidate.getHours() === hour && candidate.getMinutes() === minute &&
      candidate.getSeconds() === second && candidate.getMilliseconds() === millisecond;
    if (!matchesLocal(date)) { throw new Error('This local date/time does not exist because the timezone clock changes. Supply an explicit UTC offset.'); }
    // Detect repeated wall-clock times rather than silently choosing a DST offset.
    [-172800000, 172800000].forEach(distance => {
      const difference = new Date(date.getTime() + distance).getTimezoneOffset() - date.getTimezoneOffset();
      if (difference && matchesLocal(new Date(date.getTime() + difference * 60000))) {
        throw new Error('This local time occurs twice because the timezone clock changes. Supply an explicit UTC offset.');
      }
    });
  }
  if (date.getUTCFullYear() < 1 || date.getUTCFullYear() > 9999) { throw new Error('The converted date is outside the supported calendar range.'); }
  return date.toISOString();
}

export function orderedDataSets(solution: SolutionDefinition, environment: DeploymentEnvironment): DataSetDefinition[] {
  validateDataSets(solution);
  const result: DataSetDefinition[] = [];
  const visit = (dataset: DataSetDefinition): void => {
    if (result.some(value => value.id === dataset.id)) { return; }
    Object.keys(dataset.lookupDataSets).forEach(fieldId => visit(solution.dataSets.filter(value => value.id === dataset.lookupDataSets[fieldId])[0]));
    result.push(dataset);
  };
  (solution.dataSets || []).filter(value => value.environments.indexOf(environment) >= 0).forEach(visit);
  return result;
}

export function csvRows(source: string): string[][] {
  const rows: string[][] = []; let row: string[] = []; let cell = ''; let quoted = false; let closed = false;
  const text = source.replace(/^\uFEFF/, '');
  for (let index = 0; index < text.length; index++) {
    const character = text.charAt(index);
    if (quoted) {
      if (character === '"') {
        if (text.charAt(index + 1) === '"') { cell += '"'; index++; } else { quoted = false; closed = true; }
      } else { cell += character; }
    } else if (character === ',' || character === '\r' || character === '\n') {
      row.push(cell); cell = ''; closed = false;
      if (character !== ',') {
        if (character === '\r' && text.charAt(index + 1) === '\n') { index++; }
        rows.push(row); row = [];
      }
    } else {
      if (closed || character === '"' && cell.length > 0) { throw new Error('Malformed CSV quoting.'); }
      if (character === '"') { quoted = true; } else { cell += character; }
    }
  }
  if (quoted) { throw new Error('CSV contains an unterminated quoted value.'); }
  if (row.length || cell || closed) { row.push(cell); rows.push(row); }
  return rows;
}

function importValue(value: DataValue, field: FieldDefinition, dataset: DataSetDefinition, solution: SolutionDefinition, csv: boolean,
  dates: DataImportDateOptions): DataValue {
  if (field.type === 'Lookup' && value !== undefined && !(typeof value === 'object' && !value)) {
    const target = (solution.dataSets || []).filter(candidate => candidate.id === dataset.lookupDataSets[field.id])[0];
    if (!target) {
      throw new Error('In Data, select dataset "' + dataset.name + '" and set "' + field.title +
        ' - Lookup Dataset" to the dataset for the referenced list. If the dropdown is empty, create a dataset for that list and configure its matching-key column, then return here. ' +
        'Import matching-key values from that dataset, not native SharePoint item IDs. Save this draft configuration and retry the import; no deployment is needed.');
    }
    if (csv && typeof value === 'string') {
      const resource = solution.resources.filter(candidate => candidate.id === target.resourceId)[0];
      const keyField = resource.fields.filter(candidate => candidate.id === target.keyFieldId)[0];
      return importValue(value, keyField, target, solution, true, dates);
    }
  }
  if (field.type === 'DateTime' && typeof value === 'string') { return importDataDate(value, dates); }
  if (!csv || typeof value !== 'string') { return value; }
  if (field.type === 'Boolean') {
    if (!/^(true|false)$/i.test(value)) { throw new Error('CSV boolean values must be true or false: ' + field.title); }
    return value.toLowerCase() === 'true';
  }
  if (field.type === 'Number' || field.type === 'Currency') {
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(value)) { throw new Error('Invalid CSV number: ' + field.title); }
    return Number(value);
  }
  if (field.type === 'MultiChoice') { return value.split(';'); }
  if (field.type === 'URL') { return { url: value, description: '' }; }
  return value;
}

export function parseDataImport(source: string, csv: boolean): DataImportSource {
  if (source.length > 2000000) { throw new Error('Row imports are limited to 2 MB.'); }
  let objects: { [name: string]: DataValue }[];
  let columns: string[] = [];
  if (csv) {
    const rows = csvRows(source);
    if (!rows.length) { throw new Error('CSV needs a header row.'); }
    const headers = rows.shift();
    if (headers.some((name, index) => !name.trim() || headers.some((other, otherIndex) => index !== otherIndex && name.toLowerCase() === other.toLowerCase()))) {
      throw new Error('CSV headers must be nonempty and unique.');
    }
    columns = headers;
    objects = rows.map(row => {
      if (row.length !== headers.length) { throw new Error('CSV row length does not match its headers.'); }
      const object: { [name: string]: DataValue } = {};
      headers.forEach((name, index) => Object.defineProperty(object, name, { value: row[index], enumerable: true }));
      return object;
    });
  } else { objects = JSON.parse(source.replace(/^\uFEFF/, '')); }
  if (!Array.isArray(objects) || objects.length > 1000) { throw new Error('Import a JSON array or CSV containing at most 1,000 records.'); }
  objects.forEach(object => {
    if (!object || typeof object !== 'object' || Array.isArray(object)) { throw new Error('Each imported row must be an object.'); }
    Object.keys(object).forEach(name => { if (columns.indexOf(name) < 0) { columns.push(name); } });
  });
  return { columns, rows: objects, csv };
}

export function autoDataMapping(source: DataImportSource, solution: SolutionDefinition, dataset: DataSetDefinition): DataColumnMapping[] {
  const resource = solution.resources.filter(value => value.id === dataset.resourceId)[0];
  if (!resource) { throw new Error('Choose a target list before importing rows.'); }
  const fields = dataFields(resource).filter(field => field.type !== 'User');
  return fields.map((field): DataColumnMapping => {
    const internal = source.columns.filter(name => name.toLowerCase() === field.internalName.toLowerCase() &&
      fields.filter(candidate => candidate.internalName.toLowerCase() === name.toLowerCase()).length === 1);
    const display = source.columns.filter(name => name.toLowerCase() === field.title.toLowerCase() &&
      fields.filter(candidate => candidate.title.toLowerCase() === name.toLowerCase() || candidate.internalName.toLowerCase() === name.toLowerCase()).length === 1);
    const matches = internal.length ? internal : display;
    return { fieldId: field.id, mode: matches.length === 1 ? 'column' : 'ignore', column: matches.length === 1 ? matches[0] : '', value: '' };
  });
}

function mappedImportFields(source: DataImportSource, mappings: DataColumnMapping[], solution: SolutionDefinition,
  dataset: DataSetDefinition): FieldDefinition[] {
  const resource = solution.resources.filter(value => value.id === dataset.resourceId)[0];
  if (!resource) { throw new Error('Choose a target list before importing rows.'); }
  const fields = dataFields(resource).filter(field => field.type !== 'User');
  if (mappings.length !== fields.length || fields.some(field => mappings.filter(mapping => mapping.fieldId === field.id).length !== 1)) {
    throw new Error('Every supported destination column needs exactly one mapping.');
  }
  mappings.forEach(mapping => {
    if (['column', 'ignore', 'static', 'expression'].indexOf(mapping.mode) < 0 || mapping.mode === 'column' && source.columns.indexOf(mapping.column) < 0) {
      throw new Error('Choose a valid source column, Ignore, Static Value or Expression.');
    }
    if (mapping.fieldId === dataset.keyFieldId && mapping.mode === 'ignore') { throw new Error('The dataset matching-key column cannot be ignored.'); }
  });
  return fields;
}

function mappedImportValue(source: DataImportSource, mapping: DataColumnMapping, field: FieldDefinition,
  object: { [name: string]: DataValue }, solution: SolutionDefinition, dataset: DataSetDefinition,
  dates: DataImportDateOptions = { order: 'auto', timezone: 'local' }): DataValue {
  if (mapping.mode === 'ignore' || mapping.mode === 'column' &&
    (!Object.prototype.hasOwnProperty.call(object, mapping.column) || source.csv && object[mapping.column] === '')) { return undefined; }
  if (mapping.mode === 'expression') {
    const result = evaluateExpression(compileExpression(source.columns, mapping.expression), object);
    return importValue(result, field, dataset, solution, true, dates);
  }
  return importValue(mapping.mode === 'static' ? mapping.value : object[mapping.column], field, dataset, solution,
    source.csv || mapping.mode === 'static', dates);
}

export function dataImportChoiceIssues(source: DataImportSource, mappings: DataColumnMapping[], solution: SolutionDefinition,
  dataset: DataSetDefinition): DataChoiceIssue[] {
  const issues: DataChoiceIssue[] = [];
  mappedImportFields(source, mappings, solution, dataset).filter(field => field.type === 'Choice' || field.type === 'MultiChoice').forEach(field => {
    const mapping = mappings.filter(value => value.fieldId === field.id)[0];
    source.rows.forEach((object, index) => {
      let value: DataValue;
      try { value = mappedImportValue(source, mapping, field, object, solution, dataset); } catch (error) {
        throw new Error('Imported row ' + (index + 1) + ', column "' + field.title + '" (' + field.internalName + '): ' + error.message);
      }
      const choices = field.type === 'Choice' ? typeof value === 'string' && value !== '' ? [value] : [] :
        Array.isArray(value) ? value.filter(choice => typeof choice === 'string') : [];
      choices.filter(choice => field.choices.indexOf(choice) < 0).forEach(choice => {
        let issue = issues.filter(candidate => candidate.fieldId === field.id && candidate.value === choice)[0];
        if (!issue) { issue = { fieldId: field.id, value: choice, rows: [] }; issues.push(issue); }
        if (issue.rows.indexOf(index + 1) < 0) { issue.rows.push(index + 1); }
      });
    });
  });
  return issues;
}

function resolvedChoiceValue(value: DataValue, field: FieldDefinition, resolutions: DataChoiceResolution[]): DataValue {
  const decisions = resolutions.filter(resolution => resolution.fieldId === field.id);
  if (!decisions.length) { return value; }
  const resolve = (choice: string): string => {
    const resolution = decisions.filter(candidate => candidate.value === choice)[0];
    return !resolution || resolution.mode === 'add' ? choice : resolution.mode === 'ignore' ? undefined : resolution.target;
  };
  if (field.type === 'Choice' && typeof value === 'string') { return resolve(value); }
  if (field.type === 'MultiChoice' && Array.isArray(value) && value.every(choice => typeof choice === 'string')) {
    if (value.some((choice, index) => value.indexOf(choice) !== index)) { throw new Error('Multichoice values must be unique before mapping.'); }
    const mapped = value.map(resolve).filter(choice => choice !== undefined).filter((choice, index, choices) => choices.indexOf(choice) === index);
    return value.length && !mapped.length ? undefined : mapped;
  }
  return value;
}

function buildMappedDataRows(source: DataImportSource, mappings: DataColumnMapping[], solution: SolutionDefinition,
  dataset: DataSetDefinition, dates: DataImportDateOptions, resolutions: DataChoiceResolution[]): DataRow[] {
  const fields = mappedImportFields(source, mappings, solution, dataset);
  return source.rows.map((object, index) => {
    const values: { [fieldId: string]: DataValue } = {};
    mappings.forEach(mapping => {
      const field = fields.filter(candidate => candidate.id === mapping.fieldId)[0];
      try {
        const value = resolvedChoiceValue(mappedImportValue(source, mapping, field, object, solution, dataset, dates), field, resolutions);
        if (value !== undefined) { Object.defineProperty(values, field.id, { value, enumerable: true, writable: true, configurable: true }); }
      } catch (error) {
        throw new Error('Imported row ' + (index + 1) + ', column "' + field.title + '" (' + field.internalName + '): ' + error.message);
      }
    });
    return { id: newId(), values };
  });
}

export function mappedDataRows(source: DataImportSource, mappings: DataColumnMapping[], solution: SolutionDefinition,
  dataset: DataSetDefinition, replace: boolean, dates: DataImportDateOptions = { order: 'auto', timezone: 'local' }): DataRow[] {
  const imported = buildMappedDataRows(source, mappings, solution, dataset, dates, []);
  return validateImportedRows(imported, solution, dataset, replace);
}

export function reviewMappedDataImport(source: DataImportSource, mappings: DataColumnMapping[], solution: SolutionDefinition,
  dataset: DataSetDefinition, replace: boolean, dates: DataImportDateOptions = { order: 'auto', timezone: 'local' },
  resolutions: DataChoiceResolution[] = [], rowFiles?: DataRowFile[]): DataImportReview {
  const issues = dataImportChoiceIssues(source, mappings, solution, dataset);
  if (!Array.isArray(resolutions)) { throw new Error('Choice resolutions must be a reviewed list.'); }
  resolutions.forEach((resolution, index) => {
    if (!resolution || typeof resolution.fieldId !== 'string' || typeof resolution.value !== 'string' || typeof resolution.target !== 'string' ||
      ['map', 'add', 'ignore'].indexOf(resolution.mode) < 0 ||
      !issues.some(issue => issue.fieldId === resolution.fieldId && issue.value === resolution.value) ||
      resolutions.some((other, otherIndex) => otherIndex < index && other.fieldId === resolution.fieldId && other.value === resolution.value)) {
      throw new Error('Choice resolutions are invalid, duplicated or no longer match the reviewed column mappings.');
    }
  });
  const fields = dataFields(solution.resources.filter(candidate => candidate.id === dataset.resourceId)[0]);
  const unresolved = issues.filter(issue => !resolutions.some(resolution => resolution.fieldId === issue.fieldId && resolution.value === issue.value));
  if (unresolved.length) {
    const issue = unresolved[0]; const field = fields.filter(candidate => candidate.id === issue.fieldId)[0];
    throw new Error('Resolve ' + unresolved.length + ' unavailable choice value(s) before importing. Column "' + field.title + '" (' +
      field.internalName + '), value ' + JSON.stringify(issue.value) + ', imported rows ' + issue.rows.join(', ') + '.');
  }
  const next = clone(solution); const resource = next.resources.filter(candidate => candidate.id === dataset.resourceId)[0];
  const additions: { fieldId: string; value: string }[] = [];
  resolutions.forEach(resolution => {
    const field = resource.fields.filter(candidate => candidate.id === resolution.fieldId)[0];
    if (resolution.mode === 'map' && fields.filter(candidate => candidate.id === field.id)[0].choices.indexOf(resolution.target) < 0) {
      throw new Error('Choose an existing draft choice for ' + field.title + ': ' + JSON.stringify(resolution.target));
    }
    if (resolution.mode === 'ignore' && (field.required || field.id === dataset.keyFieldId)) {
      throw new Error('Choice values cannot be ignored for a required or matching-key column: ' + field.title);
    }
    if (resolution.mode === 'add') { field.choices.push(resolution.value); additions.push({ fieldId: field.id, value: resolution.value }); }
  });
  if (additions.length) { validateResource(resource); }
  const target = (next.dataSets || []).filter(candidate => candidate.id === dataset.id)[0];
  if (!target) { throw new Error('The imported dataset must be part of this solution.'); }
  const rows = buildMappedDataRows(source, mappings, next, target, dates, resolutions);
  if (rowFiles) {
    if (rowFiles.length !== rows.length) { throw new Error('Every imported library row requires exactly one file mapping.'); }
    rows.forEach((row, index) => row.file = clone(rowFiles[index]));
  }
  target.rows = replace ? rows : mergeDataRows(target.rows, rows, target.keyFieldId);
  validateDataSets(next);
  return { solution: next, rows, additions };
}

export function importDataRows(source: string, csv: boolean, solution: SolutionDefinition, dataset: DataSetDefinition, replace: boolean = false,
  dates: DataImportDateOptions = { order: 'auto', timezone: 'local' }): DataRow[] {
  const resource = solution.resources.filter(value => value.id === dataset.resourceId)[0];
  if (!resource) { throw new Error('Choose a target list before importing rows.'); }
  const fields = dataFields(resource);
  const objects = parseDataImport(source, csv).rows;
  const imported = objects.map((object, index) => {
    const values: { [fieldId: string]: DataValue } = {};
    Object.keys(object).forEach(name => {
      const internal = fields.filter(candidate => candidate.internalName.toLowerCase() === name.toLowerCase());
      const matches = internal.length ? internal : fields.filter(candidate => candidate.title.toLowerCase() === name.toLowerCase());
      if (matches.length !== 1) { throw new Error('Unknown or ambiguous data column: ' + name + '. Use internal names for ambiguous labels.'); }
      const field = matches[0];
      if (Object.prototype.hasOwnProperty.call(values, field.id)) { throw new Error('The same column was imported twice: ' + field.title); }
      if (!(csv && object[name] === '')) {
        try { values[field.id] = importValue(object[name], field, dataset, solution, csv, dates); } catch (error) {
          throw new Error('Imported row ' + (index + 1) + ', column "' + field.title + '" (' + field.internalName + '): ' + error.message);
        }
      }
    });
    return { id: newId(), values };
  });
  return validateImportedRows(imported, solution, dataset, replace);
}

function validateImportedRows(imported: DataRow[], solution: SolutionDefinition, dataset: DataSetDefinition, replace: boolean): DataRow[] {
  const check = clone(solution);
  const target = (check.dataSets || []).filter(candidate => candidate.id === dataset.id)[0];
  if (!target) { throw new Error('The imported dataset must be part of this solution.'); }
  target.rows = replace ? imported : mergeDataRows(target.rows, imported, target.keyFieldId);
  validateDataSets(check);
  return imported;
}

export function mergeDataRows(existing: DataRow[], incoming: DataRow[], keyFieldId: string): DataRow[] {
  const result = clone(existing); const keys: string[] = [];
  incoming.forEach(row => {
    const key = dataKey(row.values[keyFieldId]);
    if (keys.indexOf(key) >= 0) { throw new Error('Imported rows contain duplicate matching keys.'); }
    keys.push(key);
    const previous = result.filter(candidate => dataKey(candidate.values[keyFieldId]) === key)[0];
    if (previous) {
      previous.values = { ...previous.values, ...row.values };
      if (row.file) { previous.file = clone(row.file); }
    } else { result.push(clone(row)); }
  });
  return result;
}

export function dataFileRows(solution: SolutionDefinition, dataset: DataSetDefinition): string {
  const fields = dataFields(solution.resources.filter(value => value.id === dataset.resourceId)[0]);
  return JSON.stringify(dataset.rows.map(row => {
    const result: { [name: string]: DataValue } = {};
    Object.keys(row.values).forEach(id => Object.defineProperty(result, fields.filter(field => field.id === id)[0].internalName,
      { value: row.values[id], enumerable: true }));
    if (row.file) {
      if (['FilePath', 'FileMode', 'SourceFile'].some(name => Object.prototype.hasOwnProperty.call(result, name))) {
        throw new Error('Library export column names conflict with FilePath, FileMode or SourceFile. Export the complete solution package instead.');
      }
      result.FilePath = row.file.path; result.FileMode = row.file.mode === 'metadata' ? 'Metadata' : 'Upload';
      if (row.file.mode === 'create') { result.SourceFile = row.file.path; }
    }
    return result;
  }), undefined, 2);
}

export function normalizedDataValue(value: DataValue, field: FieldDefinition): string {
  if (field.type === 'MultiChoice' && (value === undefined || typeof value === 'object' && !value)) { return '[]'; }
  if (value === undefined || value === '' || typeof value === 'object' && !value) { return 'empty'; }
  if (field.type === 'DateTime') { return String(Date.parse(value as string)); }
  if (field.type === 'MultiChoice') { return JSON.stringify((value as string[]).slice().sort()); }
  return JSON.stringify(value);
}

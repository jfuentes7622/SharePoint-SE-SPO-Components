import { ResourceDefinition, FieldType, xml } from './engine';
import * as strings from 'SolutionInfrastructureWebPartStrings';

export interface ViewColumn {
  name: string; title: string; type: FieldType; choices: string[];
  valueType: string; filter: boolean; sort: boolean; group: boolean;
}
export interface ViewFilter {
  field: string; operator: string; value: string; source: 'literal' | 'today' | 'me';
}
export interface ViewOrder { field: string; ascending: boolean; }
export interface ViewQueryDesign {
  filters: ViewFilter[]; join: 'And' | 'Or'; sorts: ViewOrder[]; groups: ViewOrder[]; collapse: boolean;
}
export interface ViewQueryRead { supported: boolean; design?: ViewQueryDesign; }

export function viewColumns(resource: ResourceDefinition): ViewColumn[] {
  const result: ViewColumn[] = [];
  const add = (name: string, title: string, type: FieldType, valueType: string = type, virtual: boolean = false): void => {
    result.push({ name, title, type, valueType, choices: [], filter: !virtual && ['Note', 'URL', 'MultiChoice'].indexOf(type) < 0,
      sort: !virtual && ['Note', 'URL', 'MultiChoice'].indexOf(type) < 0,
      group: !virtual && ['Note', 'URL', 'MultiChoice'].indexOf(type) < 0 });
  };
  const override = (resource.builtInOverrides || []).filter(value => value.internalName === 'Title')[0];
  add('ID', 'ID', 'Number', 'Counter');
  add('Title', override && override.title !== undefined ? override.title : 'Title', 'Text');
  add('Created', strings.BuiltInCreated, 'DateTime'); add('Modified', strings.BuiltInModified, 'DateTime');
  add('Author', strings.BuiltInAuthor, 'User', 'Integer'); add('Editor', strings.BuiltInEditor, 'User', 'Integer');
  add('LinkTitle', strings.ViewLinkedTitle, 'Text', 'Text', true);
  add('Edit', strings.ViewEditLink, 'Text', 'Text', true);
  if (resource.kind === 'library') {
    add('FileLeafRef', strings.BuiltInFileLeafRef, 'Text'); add('LinkFilename', strings.ViewLinkedDocument, 'Text', 'Text', true);
    add('DocIcon', strings.ViewDocumentIcon, 'Text', 'Text', true);
  }
  resource.fields.forEach(field => {
    add(field.internalName, field.title, field.type, field.type === 'User' ? 'Integer' : field.type);
    result[result.length - 1].choices = field.choices.slice();
  });
  return result;
}

export function blankViewQuery(): ViewQueryDesign {
  return { filters: [], join: 'And', sorts: [], groups: [], collapse: false };
}
export function viewFilterOperators(column: ViewColumn): string[] {
  if (!column || !column.filter) { return []; }
  const result = ['Eq', 'Neq'];
  if (['Number', 'Currency', 'DateTime'].indexOf(column.type) >= 0) { result.push('Gt', 'Geq', 'Lt', 'Leq'); }
  if (column.type === 'Text') { result.push('Contains', 'BeginsWith'); }
  return result.concat(['IsNull', 'IsNotNull']);
}
export function blankViewFilter(column: ViewColumn): ViewFilter {
  return { field: column.name, operator: 'Eq', source: column.type === 'User' ? 'me' : 'literal',
    value: column.type === 'Boolean' ? '1' : column.type === 'Choice' ? column.choices[0] || '' : '' };
}

export function writeViewQuery(design: ViewQueryDesign, columns: ViewColumn[]): string {
  const column = (name: string): ViewColumn => columns.filter(value => value.name === name)[0];
  const filters = design.filters.map(filter => {
    const field = column(filter.field);
    const id = field && (field.type === 'User' || field.type === 'Lookup');
    const reference = '<FieldRef Name="' + xml(filter.field) + '"' + (id ? ' LookupId="TRUE"' : '') + ' />';
    if (filter.operator === 'IsNull' || filter.operator === 'IsNotNull') { return '<' + filter.operator + '>' + reference + '</' + filter.operator + '>'; }
    let value = xml(filter.value);
    if (filter.source === 'me') { value = '<UserID />'; }
    if (filter.source === 'today') { value = '<Today OffsetDays="' + xml(filter.value || '0') + '" />'; }
    if (field && field.type === 'DateTime' && filter.source === 'literal') { value = xml(filter.value) + 'T00:00:00Z'; }
    return '<' + filter.operator + '>' + reference + '<Value Type="' + xml(field ? field.valueType : 'Text') + '"' +
      (field && field.type === 'DateTime' ? ' IncludeTimeValue="FALSE"' : '') + '>' + value + '</Value></' + filter.operator + '>';
  });
  let where = filters[0] || '';
  for (let index = 1; index < filters.length; index++) { where = '<' + design.join + '>' + where + filters[index] + '</' + design.join + '>'; }
  const order = (values: ViewOrder[]): string => values.map(value => '<FieldRef Name="' + xml(value.field) + '" Ascending="' +
    (value.ascending ? 'TRUE' : 'FALSE') + '" />').join('');
  return (where ? '<Where>' + where + '</Where>' : '') +
    (design.groups.length ? '<GroupBy Collapse="' + (design.collapse ? 'TRUE' : 'FALSE') + '">' + order(design.groups) + '</GroupBy>' : '') +
    (design.sorts.length ? '<OrderBy>' + order(design.sorts) + '</OrderBy>' : '');
}

export function viewQueryIssue(design: ViewQueryDesign, columns: ViewColumn[]): string {
  for (const filter of design.filters) {
    const column = columns.filter(value => value.name === filter.field)[0];
    if (!column || viewFilterOperators(column).indexOf(filter.operator) < 0) { return 'ViewInvalidFilter'; }
    if (filter.operator === 'IsNull' || filter.operator === 'IsNotNull') { continue; }
    if (filter.source === 'today') {
      if (column.type !== 'DateTime' || !/^-?\d+$/.test(filter.value) || !isFinite(Number(filter.value))) { return 'ViewInvalidDate'; }
    } else if (filter.source === 'me') {
      if (column.type !== 'User') { return 'ViewInvalidFilter'; }
    } else {
      if (!filter.value.trim()) { return 'ViewMissingValue'; }
      if (column.type === 'Boolean' && filter.value !== '1' && filter.value !== '0') { return 'ViewInvalidFilter'; }
      if (column.type === 'Choice' && column.choices.indexOf(filter.value) < 0) { return 'ViewInvalidFilter'; }
      if (['Number', 'Currency'].indexOf(column.type) >= 0 && !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(filter.value)) { return 'ViewInvalidNumber'; }
      if (['Number', 'Currency'].indexOf(column.type) >= 0 && !isFinite(Number(filter.value))) { return 'ViewInvalidNumber'; }
      if ((column.type === 'User' || column.type === 'Lookup') && (!/^[1-9]\d*$/.test(filter.value) || Number(filter.value) > 2147483647)) { return 'ViewInvalidId'; }
      if (column.type === 'DateTime') {
        const date = new Date(filter.value + 'T00:00:00Z');
        if (!/^\d{4}-\d{2}-\d{2}$/.test(filter.value) || isNaN(date.getTime()) || date.toISOString().slice(0, 10) !== filter.value) { return 'ViewInvalidDate'; }
      }
    }
  }
  for (const kind of ['sorts', 'groups']) {
    const orders: ViewOrder[] = kind === 'sorts' ? design.sorts : design.groups;
    if (orders.length > 2 || orders.some((order, index) => orders.some((other, otherIndex) => otherIndex < index && other.field === order.field))) { return 'ViewInvalidOrder'; }
    if (orders.some(order => !columns.some(column => column.name === order.field && (kind === 'sorts' ? column.sort : column.group)))) { return 'ViewInvalidOrder'; }
  }
  return '';
}

function elements(parent: Element): Element[] {
  const result: Element[] = [];
  for (let index = 0; index < parent.childNodes.length; index++) {
    const node = parent.childNodes[index];
    if (node.nodeType === 1) { result.push(node as Element); } else if (node.nodeType !== 3 || node.nodeValue.trim()) { return undefined; }
  }
  return result;
}
function attributes(element: Element, allowed: string[]): boolean {
  for (let index = 0; index < element.attributes.length; index++) {
    if (allowed.indexOf(element.attributes[index].name) < 0) { return false; }
  }
  return true;
}
function booleanAttribute(element: Element, name: string): boolean {
  return !element.hasAttribute(name) || /^(TRUE|FALSE)$/.test(element.getAttribute(name));
}

export function readViewQuery(query: string, columns: ViewColumn[]): ViewQueryRead {
  const unsupported: ViewQueryRead = { supported: false };
  if (/<!|<\?/.test(query) || query.length > 10000) { return unsupported; }
  const document = new DOMParser().parseFromString('<Query>' + query + '</Query>', 'text/xml');
  if (document.getElementsByTagName('parsererror').length) { return unsupported; }
  const roots = elements(document.documentElement);
  if (!roots || roots.some((root, index) => roots.some((other, otherIndex) => otherIndex < index && root.tagName === other.tagName))) { return unsupported; }
  const design = blankViewQuery();
  let join = '';
  const readFilter = (element: Element, depth: number): boolean => {
    if (depth > 32 || !attributes(element, [])) { return false; }
    const children = elements(element);
    if (!children) { return false; }
    if (element.tagName === 'And' || element.tagName === 'Or') {
      if (children.length !== 2 || (join && join !== element.tagName)) { return false; }
      join = element.tagName; design.join = element.tagName === 'And' ? 'And' : 'Or';
      return children.every(child => readFilter(child, depth + 1));
    }
    const reference = children[0];
    if (!reference || reference.tagName !== 'FieldRef' || !attributes(reference, ['Name', 'LookupId']) ||
      !elements(reference) || elements(reference).length) { return false; }
    const column = columns.filter(value => value.name === reference.getAttribute('Name'))[0];
    if (!column || viewFilterOperators(column).indexOf(element.tagName) < 0) { return false; }
    const filter = blankViewFilter(column); filter.operator = element.tagName;
    const id = column.type === 'User' || column.type === 'Lookup';
    const empty = filter.operator === 'IsNull' || filter.operator === 'IsNotNull';
    if (id && !empty && reference.getAttribute('LookupId') !== 'TRUE') { return false; }
    if (reference.hasAttribute('LookupId') && (!id || reference.getAttribute('LookupId') !== 'TRUE')) { return false; }
    if (empty) {
      if (children.length !== 1) { return false; }
    } else {
      const value = children[1];
      if (children.length !== 2 || value.tagName !== 'Value' || !attributes(value, ['Type', 'IncludeTimeValue']) ||
        value.getAttribute('Type') !== column.valueType ||
        (value.hasAttribute('IncludeTimeValue') && (column.type !== 'DateTime' || value.getAttribute('IncludeTimeValue') !== 'FALSE'))) { return false; }
      const tokens: Element[] = [];
      for (let index = 0; index < value.childNodes.length; index++) {
        const node = value.childNodes[index];
        if (node.nodeType === 1) { tokens.push(node as Element); } else if (node.nodeType !== 3 || (tokens.length && node.nodeValue.trim())) { return false; }
      }
      if (tokens.length) {
        const token = tokens[0];
        if (tokens.length !== 1 || !elements(token) || elements(token).length) { return false; }
        if (column.type === 'User' && token.tagName === 'UserID' && attributes(token, [])) { filter.source = 'me'; filter.value = ''; } else if (column.type === 'DateTime' && token.tagName === 'Today' && attributes(token, ['OffsetDays'])) {
          filter.source = 'today'; filter.value = token.getAttribute('OffsetDays') || '0';
        } else { return false; }
        if (value.textContent.trim()) { return false; }
      } else {
        filter.source = 'literal'; filter.value = value.textContent;
        if (column.type === 'DateTime') {
          if (!/^\d{4}-\d{2}-\d{2}T00:00:00Z$/.test(filter.value)) { return false; }
          filter.value = filter.value.slice(0, 10);
        }
      }
    }
    design.filters.push(filter);
    return true;
  };
  for (const root of roots) {
    const children = elements(root);
    if (!children) { return unsupported; }
    if (root.tagName === 'Where') {
      if (!attributes(root, []) || children.length !== 1 || !readFilter(children[0], 0)) { return unsupported; }
    } else if (root.tagName === 'OrderBy' || root.tagName === 'GroupBy') {
      const grouping = root.tagName === 'GroupBy';
      if (!attributes(root, grouping ? ['Collapse'] : []) || !booleanAttribute(root, 'Collapse') || !children.length || children.length > 2) { return unsupported; }
      const orders: ViewOrder[] = [];
      for (const reference of children) {
        if (reference.tagName !== 'FieldRef' || !attributes(reference, ['Name', 'Ascending']) || !booleanAttribute(reference, 'Ascending') ||
          !elements(reference) || elements(reference).length) { return unsupported; }
        orders.push({ field: reference.getAttribute('Name'), ascending: reference.getAttribute('Ascending') !== 'FALSE' });
      }
      if (grouping) { design.groups = orders; design.collapse = root.getAttribute('Collapse') === 'TRUE'; } else { design.sorts = orders; }
    } else { return unsupported; }
  }
  return viewQueryIssue(design, columns) ? unsupported : { supported: true, design };
}

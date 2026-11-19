export interface StorageField {
  InternalName: string; EntityPropertyName?: string; TypeAsString: string; ReadOnlyField: boolean;
}
export function storageFieldMatches(field: { InternalName: string }, name: string): boolean {
  return typeof field.InternalName === 'string' &&
    field.InternalName.replace(/_x([0-9a-f]{4})_/gi, (encoded: string, hex: string) => String.fromCharCode(parseInt(hex, 16))) === name;
}
export function storageFieldProperties(fields: StorageField[], names: string[], writing: boolean): { [name: string]: string } {
  const properties: { [name: string]: string } = {};
  for (const name of names) {
    const matches = fields.filter(field => storageFieldMatches(field, name));
    if (matches.length !== 1 || matches[0].TypeAsString !== (name === 'ReporterPublication' ? 'Note' : 'Text') ||
        writing && matches[0].ReadOnlyField !== false) {
      throw new Error('Documents storage field is missing, incompatible or not writable: ' + name +
        '. Observed: ' + (matches.length ? matches.map(field => field.InternalName + ' (type=' + field.TypeAsString +
          ', read-only=' + field.ReadOnlyField + ')').join(', ') : 'missing') +
        '. Use Initialize/repair in Manager Storage Access before retrying.');
    }
    const property = matches[0].EntityPropertyName;
    if (typeof property !== 'string' || !/^[A-Za-z_][A-Za-z0-9_]{0,127}$/.test(property) ||
        ['__metadata', '__proto__', 'constructor', 'prototype', 'id'].indexOf(property.toLowerCase()) >= 0 ||
        Object.keys(properties).some(key => properties[key].toLowerCase() === property.toLowerCase())) {
      throw new Error('Documents storage has an unverifiable or conflicting REST property for field ' + name +
        '. Inspect/repair the manager Documents library before retrying.');
    }
    properties[name] = property;
  }
  return properties;
}

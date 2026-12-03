import { DataValue, validateLibraryDataPath } from './engine';
import { DataImportSource, DataImportFile } from './dataEngine';

export interface ExistingListChoice { Id: string; Title: string; BaseTemplate: number; }
export interface ExistingListField {
  InternalName: string; Title: string; TypeAsString: string; Hidden: boolean; ReadOnlyField: boolean;
  LookupField?: string;
}
export interface ExistingListRecord { id: number; values: { [name: string]: DataValue }; file?: DataImportFile; }
export interface ExistingListPage { rows: ExistingListRecord[]; excluded: string[]; }
export interface ExistingListTransport {
  request<T>(path: string): Promise<T>;
  collection<T>(path: string): Promise<T[]>;
  file?(listId: string, itemId: number, etag: string, path: string, size: number): Promise<Uint8Array>;
}
export class ExistingListDataReader {
  public constructor(private transport: ExistingListTransport, private library: boolean = false) {}
  public async lists(): Promise<ExistingListChoice[]> {
    const lists = await this.transport.collection<ExistingListChoice & { Hidden: boolean }>(
      '/web/lists?$select=Id,Title,BaseTemplate,Hidden&$filter=Hidden eq false');
    return lists.filter(list => list.BaseTemplate === (this.library ? 101 : 100)).sort((a, b) => a.Title.localeCompare(b.Title));
  }
  public async page(listId: string, afterId: number = 0): Promise<ExistingListPage> {
    if (!/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(listId) ||
        !isFinite(afterId) || afterId < 0 || Math.floor(afterId) !== afterId) { throw new Error('Invalid source list or page.'); }
    const path = "/web/lists(guid'" + listId + "')";
    const list = await this.transport.request<{ BaseTemplate: number; RootFolder?: { ServerRelativeUrl: string } }>(
      path + (this.library ? '?$select=BaseTemplate,RootFolder/ServerRelativeUrl&$expand=RootFolder' : '?$select=BaseTemplate'));
    if (list.BaseTemplate !== (this.library ? 101 : 100)) { throw new Error('Choose a supported generic list or document library matching this dataset.'); }
    const fields = await this.transport.collection<ExistingListField>(path + '/fields');
    const supported = ['Text', 'Note', 'Choice', 'MultiChoice', 'Number', 'Currency', 'Boolean', 'DateTime', 'Lookup'];
    const writable = fields.filter(field => !field.Hidden && !field.ReadOnlyField && field.InternalName !== 'Attachments');
    const usable = writable.filter(field => supported.indexOf(field.TypeAsString) >= 0 &&
      /^[A-Za-z_][A-Za-z0-9_]*$/.test(field.InternalName) &&
      (field.TypeAsString !== 'Lookup' || !!field.LookupField && field.LookupField !== 'ID' &&
        /^[A-Za-z_][A-Za-z0-9_]*$/.test(field.LookupField)));
    const lookups = usable.filter(field => field.TypeAsString === 'Lookup');
    if (this.library && usable.some(field => ['filepath', 'filemode', 'sourcefile'].indexOf(field.InternalName.toLowerCase()) >= 0)) {
      throw new Error('Source library columns conflict with the FilePath/FileMode/SourceFile import controls. Use a CSV/JSON with distinct mapping headers.');
    }
    const select = ['Id'].concat(usable.map(field => field.TypeAsString === 'Lookup' ?
      field.InternalName + '/' + field.LookupField : field.InternalName));
    if (this.library) { select.push('FileRef', 'File/Length', 'File/ETag'); }
    const expand = lookups.map(field => field.InternalName).concat(this.library ? ['File'] : []);
    const response = await this.transport.request<{ results: { Id: number; [name: string]: Object | string | number | boolean }[] }>(
      path + '/items?$select=' + select.join(',') + (expand.length ? '&$expand=' + expand.join(',') : '') +
      '&$filter=Id gt ' + afterId + (this.library ? ' and FSObjType eq 0' : '') + '&$orderby=Id&$top=50');
    if (!response || !Array.isArray(response.results) || response.results.length > 50) { throw new Error('Unexpected source-list page response.'); }
    const rows = response.results.map(item => {
      if (typeof item.Id !== 'number' || item.Id <= afterId || Math.floor(item.Id) !== item.Id) { throw new Error('Unexpected source item identity.'); }
      const values: { [name: string]: DataValue } = {};
      usable.forEach(field => {
        let value = item[field.InternalName];
        if (field.TypeAsString === 'Lookup' && value && typeof value === 'object') {
          value = (value as { [name: string]: Object | string | number | boolean })[field.LookupField];
        }
        if (field.TypeAsString === 'MultiChoice' && value && typeof value === 'object') {
          value = (value as { results: string[] }).results;
        }
        if (value === undefined || !value && typeof value === 'object') { return; }
        if (typeof value !== 'string' && typeof value !== 'number' && typeof value !== 'boolean' &&
            !(Array.isArray(value) && value.every(entry => typeof entry === 'string'))) {
          throw new Error('Unsupported source value in ' + field.Title + '; no records were imported.');
        }
        values[field.InternalName] = value as DataValue;
      });
      let file: DataImportFile;
      if (this.library) {
        const root = list.RootFolder && list.RootFolder.ServerRelativeUrl;
        const url = item.FileRef;
        const binary = item.File as { Length: string; ETag: string };
        const metadata = item.__metadata as { etag: string };
        if (!root || typeof url !== 'string' || url.indexOf(root + '/') !== 0 || !binary || !metadata || !metadata.etag ||
          !binary.ETag || !/^\d+$/.test(binary.Length)) { throw new Error('Source document identity, size or ETag could not be verified.'); }
        const relative = url.slice(root.length + 1);
        validateLibraryDataPath(relative);
        values.FilePath = relative; values.SourceFile = relative;
        file = { path: relative, size: Number(binary.Length), read: () => {
          if (!this.transport.file) { return Promise.reject(new Error('Source file reading is unavailable.')); }
          return this.transport.file(listId, item.Id, metadata.etag, url, Number(binary.Length));
        } };
      }
      return { id: item.Id, values, ...(file ? { file } : {}) };
    });
    return { rows, excluded: fields.filter(field => usable.indexOf(field) < 0).map(field => field.Title + ' (' + field.TypeAsString + ')') };
  }
}
export function existingListImportSource(rows: ExistingListRecord[]): DataImportSource {
  if (!rows.length || rows.length > 1000) { throw new Error('Select between 1 and 1,000 source records.'); }
  const columns: string[] = [];
  rows.forEach(row => Object.keys(row.values).forEach(name => { if (columns.indexOf(name) < 0) { columns.push(name); } }));
  const source: DataImportSource = { columns, rows: rows.map(row => row.values), csv: false };
  if (JSON.stringify(source).length > 2000000) { throw new Error('Selected source records exceed the 2 MB import limit. Select fewer records.'); }
  if (rows.some(row => !!row.file)) { source.files = rows.map(row => row.file); }
  return source;
}

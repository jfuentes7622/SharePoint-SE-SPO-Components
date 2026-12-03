import * as JSZip from 'jszip';
import { sha256 } from 'js-sha256';
import { DataImportSource, DataImportFile } from './dataEngine';
import { DataRowFile, SolutionDefinition, DataRow, newId, documentExtension, documentExtensions,
  validateLibraryDataPath, maxDocumentBytes, maxDocumentTotalBytes, maxDocuments } from './engine';
import { DocumentContent } from './solutionPackage';
import { modernSamplePath, generateSampleFile } from './sampleFileGenerator';

export interface LibraryImportOptions {
  pathColumn: string; modeColumn: string; sourceColumn: string;
  defaultMode: 'Upload' | 'Generate' | 'Metadata'; includeValues: boolean;
}
export interface LibraryImportFilePlan {
  originalPath: string; path: string; mode: 'Upload' | 'Generate' | 'Metadata'; source?: DataImportFile;
}
export function defaultLibraryImportOptions(source: DataImportSource): LibraryImportOptions {
  const column = (name: string): string => source.columns.filter(value => value.toLowerCase() === name.toLowerCase())[0] || '';
  return { pathColumn: column('FilePath'), modeColumn: column('FileMode'), sourceColumn: column('SourceFile'),
    defaultMode: 'Upload', includeValues: false };
}
export function libraryImportMode(row: { [name: string]: Object }, options: LibraryImportOptions): LibraryImportFilePlan['mode'] {
  const value = options.modeColumn && Object.prototype.hasOwnProperty.call(row, options.modeColumn) ? row[options.modeColumn] : '';
  if (typeof value !== 'string') { throw new Error('File mapping values must be text: ' + options.modeColumn); }
  const text = value || options.defaultMode;
  const mode = ['Upload', 'Generate', 'Metadata'].filter(candidate => candidate.toLowerCase() === text.toLowerCase())[0] as LibraryImportFilePlan['mode'];
  if (!mode) { throw new Error('File Mode must be Upload, Generate or Metadata.'); }
  return mode;
}
export function planLibraryImport(source: DataImportSource, options: LibraryImportOptions, files: DataImportFile[]): LibraryImportFilePlan[] {
  if (!options || ['Upload', 'Generate', 'Metadata'].indexOf(options.defaultMode) < 0 ||
    [options.pathColumn, options.modeColumn, options.sourceColumn].some(name => name && source.columns.indexOf(name) < 0)) {
    throw new Error('Choose valid file mapping columns and a default file mode.');
  }
  const read = (row: { [name: string]: Object }, column: string): string => {
    if (!column || !Object.prototype.hasOwnProperty.call(row, column) || row[column] === '') { return ''; }
    if (typeof row[column] !== 'string') { throw new Error('File mapping values must be text: ' + column); }
    return row[column] as string;
  };
  const paths: string[] = [];
  return source.rows.map((row, index) => {
    try {
      const originalPath = read(row, options.pathColumn);
      validateLibraryDataPath(originalPath);
      const mode = libraryImportMode(row, options);
      const path = mode === 'Generate' ? modernSamplePath(originalPath) : originalPath;
      if (paths.indexOf(path.toLowerCase()) >= 0) { throw new Error('Duplicate destination path after filename modernization: ' + path); }
      paths.push(path.toLowerCase());
      let selected: DataImportFile;
      if (mode === 'Upload') {
        if (documentExtensions.indexOf(documentExtension(path)) < 0) { throw new Error('Unsupported supplied file type; legacy files are not renamed or converted.'); }
        const sourcePath = read(row, options.sourceColumn) || originalPath;
        validateLibraryDataPath(sourcePath);
        const matches = files.filter(file => file.path.toLowerCase() === sourcePath.toLowerCase());
        if (matches.length !== 1) { throw new Error('Select exactly one supplied file matching Source File: ' + sourcePath); }
        selected = matches[0];
        if (selected.size < 0 || selected.size > maxDocumentBytes || Math.floor(selected.size) !== selected.size ||
          documentExtension(selected.path) !== documentExtension(path)) { throw new Error('Supplied file size/type does not match the destination.'); }
      }
      return { originalPath, path, mode, source: selected };
    } catch (error) { throw new Error('Imported file row ' + (index + 1) + ': ' + error.message); }
  });
}
export function libraryPreviewFiles(plans: LibraryImportFilePlan[]): DataRowFile[] {
  return plans.map((plan): DataRowFile => ({ path: plan.path, mode: 'metadata' }));
}
export function pruneSampleDocuments(solution: SolutionDefinition): void {
  if (!(solution.documents || []).some(document => !!document.sample)) { return; }
  if (solution.dataSets && (!Array.isArray(solution.dataSets) ||
    solution.dataSets.some(dataset => !dataset || !Array.isArray(dataset.rows) || dataset.rows.some(row => !row)))) {
    console.error('[SolutionInfrastructure] Unable to inspect incomplete dataset references; sample content was retained.'); return;
  }
  const ids: string[] = [];
  (solution.dataSets || []).forEach(dataset => dataset.rows.forEach(row => {
    if (row.file && row.file.documentId) { ids.push(row.file.documentId); }
  }));
  solution.documents = (solution.documents || []).filter(document => !document.sample || ids.indexOf(document.id) >= 0);
}
export async function materializeLibraryFiles(solution: SolutionDefinition, rows: DataRow[], plans: LibraryImportFilePlan[],
  includeValues: boolean, resourceId: string): Promise<DocumentContent[]> {
  if (rows.length !== plans.length) { throw new Error('Library file mappings changed. Review the import again.'); }
  if ((solution.documents || []).length + plans.filter(plan => plan.mode !== 'Metadata').length > maxDocuments) {
    throw new Error('Sample files and supporting documents share the existing 50-file / 100 MB solution budget.');
  }
  const uploads: DocumentContent[] = [];
  const resource = solution.resources.filter(value => value.id === resourceId)[0];
  for (let index = 0; index < rows.length; index++) {
    const row = rows[index]; const plan = plans[index];
    if (plan.mode === 'Metadata') { row.file = { path: plan.path, mode: 'metadata' }; continue; }
    const labels: { [name: string]: string } = {};
    Object.keys(row.values).forEach(id => {
      const field = resource.fields.filter(value => value.id === id)[0];
      const label = id === '$title' ? 'Title' : field.title + ' (' + field.internalName + ')';
      Object.defineProperty(labels, label, { value: typeof row.values[id] === 'string' ? row.values[id] : JSON.stringify(row.values[id]), enumerable: true });
    });
    const bytes = plan.mode === 'Generate' ? await generateSampleFile(plan.path, labels, includeValues) :
      plan.source.bytes || plan.source.read && await plan.source.read();
    if (!(bytes instanceof Uint8Array) || bytes.length > maxDocumentBytes ||
      plan.mode === 'Upload' && bytes.length !== plan.source.size) { throw new Error('Missing, changed or oversized file: ' + plan.path); }
    const documentId = newId();
    const document = { id: documentId, name: documentId + '.' + documentExtension(plan.path), contentId: newId(), revision: 1,
      uploaded: new Date().toISOString(), category: 'Sample Data', description: plan.path, sample: true, size: bytes.length, sha256: sha256(bytes) };
    solution.documents = (solution.documents || []).concat([document]);
    row.file = { path: plan.path, mode: 'create', documentId };
    uploads.push({ document, bytes });
    if (solution.documents.length > maxDocuments || solution.documents.reduce((total, value) => total + value.size, 0) > maxDocumentTotalBytes) {
      throw new Error('Sample files and supporting documents share the existing 50-file / 100 MB solution budget.');
    }
  }
  return uploads;
}

interface StreamedZipObject extends JSZip.JSZipObject {
  internalStream(type: 'uint8array'): JSZip.JSZipStreamHelper<Uint8Array>;
}
export async function readLibraryZip(bytes: Uint8Array): Promise<DataImportFile[]> {
  if (bytes.length < 22 || bytes.length > maxDocumentTotalBytes + 8000000) { throw new Error('Invalid supplied ZIP size (108 MB maximum).'); }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let end = bytes.length - 22;
  while (end >= Math.max(0, bytes.length - 65557) && view.getUint32(end, true) !== 0x06054b50) { end--; }
  if (end < 0 || view.getUint32(end, true) !== 0x06054b50 || end + 22 + view.getUint16(end + 20, true) !== bytes.length ||
    view.getUint16(end + 4, true) || view.getUint16(end + 6, true)) { throw new Error('Invalid, split or ZIP64 supplied archive.'); }
  const count = view.getUint16(end + 10, true); let position = view.getUint32(end + 16, true);
  if (!count || count > 1000 || view.getUint16(end + 8, true) !== count || position + view.getUint32(end + 12, true) !== end) {
    throw new Error('Invalid or oversized supplied ZIP directory.');
  }
  let total = 0; const entries: { path: string; size: number; crc: number }[] = []; const names: string[] = [];
  for (let index = 0; index < count; index++) {
    if (position + 46 > end || view.getUint32(position, true) !== 0x02014b50) { throw new Error('Invalid supplied ZIP entry.'); }
    const size = view.getUint32(position + 24, true); const length = view.getUint16(position + 28, true);
    const next = position + 46 + length + view.getUint16(position + 30, true) + view.getUint16(position + 32, true);
    if (next > end || view.getUint16(position + 8, true) & 1 || [0, 8].indexOf(view.getUint16(position + 10, true)) < 0 ||
      view.getUint16(position + 34, true) || (view.getUint32(position + 38, true) >>> 16 & 0xf000) === 0xa000) {
      throw new Error('Encrypted, linked or unsupported supplied ZIP entry.');
    }
    let encoded = '';
    for (let offset = 0; offset < length; offset++) { encoded += '%' + ('0' + bytes[position + 46 + offset].toString(16)).slice(-2); }
    const path = decodeURIComponent(encoded); const folder = /\/$/.test(path);
    validateLibraryDataPath(folder ? path.slice(0, -1) : path);
    if (names.indexOf(path.toLowerCase()) >= 0) { throw new Error('Duplicate supplied ZIP path.'); }
    names.push(path.toLowerCase()); total += size;
    if (size > maxDocumentBytes || total > maxDocumentTotalBytes) { throw new Error('Expanded supplied ZIP exceeds 20 MB/file or 100 MB total.'); }
    if (folder && size) { throw new Error('Supplied ZIP folders must not contain data.'); }
    if (!folder) { entries.push({ path, size, crc: view.getUint32(position + 16, true) }); }
    position = next;
  }
  if (position !== end || entries.length > maxDocuments) { throw new Error('Supplied ZIP exceeds 50 files or has an invalid directory.'); }
  const zip = await JSZip.loadAsync(bytes);
  const files: DataImportFile[] = [];
  for (const entry of entries) {
    const file = zip.file(entry.path);
    if (!file) { throw new Error('Supplied ZIP path changed during extraction.'); }
    // JSZip's bundled declarations omit its public browser streaming method.
    const streamed = file as StreamedZipObject;
    if (typeof streamed.internalStream !== 'function') { throw new Error('Bounded ZIP extraction is unavailable.'); }
    const content = await new Promise<Uint8Array>((resolve, reject) => {
      let size = 0; let crc = -1; const chunks: Uint8Array[] = [];
      const stream = streamed.internalStream('uint8array');
      stream.on('data', chunk => {
        size += chunk.length;
        if (size > entry.size) { stream.pause(); reject(new Error('Supplied ZIP expanded data exceeds its declared limit.')); return; }
        for (let offset = 0; offset < chunk.length; offset++) {
          crc ^= chunk[offset];
          for (let bit = 0; bit < 8; bit++) { crc = crc >>> 1 ^ (crc & 1 ? 0xedb88320 : 0); }
        }
        chunks.push(chunk);
      }).on('error', reject).on('end', () => {
        if (size !== entry.size || ((crc ^ -1) >>> 0) !== entry.crc) { reject(new Error('Supplied ZIP size/CRC verification failed.')); return; }
        const result = new Uint8Array(size); let offset = 0;
        chunks.forEach(chunk => { result.set(chunk, offset); offset += chunk.length; }); resolve(result);
      }).resume();
    });
    files.push({ path: entry.path, size: entry.size, bytes: content });
  }
  return files;
}

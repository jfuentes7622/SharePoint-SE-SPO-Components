import * as JSZip from 'jszip';
import { validateLibraryDataPath } from './engine';

const maxContentLength: number = 200000;
const xmlDeclaration: string = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const relationshipNamespace: string = 'http://schemas.openxmlformats.org/package/2006/relationships';
const officeRelationship: string = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

/** Modernizes generated sample names only; never converts existing binary content. */
export function modernSamplePath(path: string): string {
  validateLibraryDataPath(path);
  const modern: string = path.replace(/\.doc$/i, '.docx').replace(/\.xls$/i, '.xlsx');
  validateLibraryDataPath(modern);
  if (!/\.(docx|xlsx|pdf|txt)$/i.test(modern)) {
    throw new Error('Generated samples support only DOCX, XLSX, PDF and TXT filenames.');
  }
  validateText(modern);
  return modern;
}

function validateText(text: string): void {
  if (typeof text !== 'string') { throw new Error('Sample labels and values must be strings.'); }
  for (let index: number = 0; index < text.length; index++) {
    const code: number = text.charCodeAt(index);
    if (code >= 0xd800 && code <= 0xdbff) {
      const next: number = text.charCodeAt(++index);
      if (next >= 0xdc00 && next <= 0xdfff) { continue; }
    } else if (!(code < 32 && code !== 9 && code !== 10 && code !== 13) &&
      !(code >= 0xdc00 && code <= 0xdfff) && code !== 0xfffe && code !== 0xffff) { continue; }
    throw new Error('Sample text contains invalid XML characters or an unpaired Unicode surrogate. Remove those characters and retry.');
  }
}

function xml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}

function utf8(text: string): Uint8Array {
  const bytes: number[] = [];
  for (let index: number = 0; index < text.length; index++) {
    let code: number = text.charCodeAt(index);
    if (code >= 0xd800 && code <= 0xdbff) {
      code = 0x10000 + (code - 0xd800) * 1024 + text.charCodeAt(++index) - 0xdc00;
    }
    if (code < 0x80) { bytes.push(code); } else if (code < 0x800) {
      bytes.push(0xc0 | code >> 6, 0x80 | code & 63);
    } else if (code < 0x10000) {
      bytes.push(0xe0 | code >> 12, 0x80 | code >> 6 & 63, 0x80 | code & 63);
    } else { bytes.push(0xf0 | code >> 18, 0x80 | code >> 12 & 63, 0x80 | code >> 6 & 63, 0x80 | code & 63); }
  }
  return new Uint8Array(bytes);
}

function contentLines(path: string, values: { [label: string]: string }, includeValues: boolean): string[] {
  const parts: string[] = [path.split('/').pop(), 'Generated Sample Document', ''];
  let length: number = parts.join('\n').length;
  if (includeValues) {
    if (!values || typeof values !== 'object' || Array.isArray(values)) {
      throw new Error('Sample values must be a label-to-string object.');
    }
    const labels: string[] = Object.keys(values).sort();
    for (const label of labels) {
      const value: string = values[label];
      if (typeof value !== 'string') { throw new Error('Sample labels and values must be strings.'); }
      length += label.length + value.length + 3;
      if (length > maxContentLength) { throw new Error('Sample content exceeds the 200,000 character limit. Reduce the included values.'); }
      validateText(label);
      validateText(value);
      parts.push(label + ': ' + value);
    }
  }
  return parts.join('\n').replace(/\r\n?/g, '\n').split('\n');
}

function relationships(type: string, target: string): string {
  return xmlDeclaration + '<Relationships xmlns="' + relationshipNamespace + '"><Relationship Id="rId1" Type="' +
    officeRelationship + type + '" Target="' + target + '"/></Relationships>';
}

function contentTypes(overrides: string): string {
  return xmlDeclaration + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' + overrides + '</Types>';
}

function override(part: string, type: string): string {
  return '<Override PartName="/' + part + '" ContentType="application/vnd.openxmlformats-officedocument.' + type + '+xml"/>';
}

function addXml(zip: JSZip, name: string, text: string): void {
  zip.file(name, text, { date: new Date(Date.UTC(2000, 0, 1)), createFolders: false });
}

function wordFile(lines: string[]): JSZip {
  const zip: JSZip = new JSZip();
  addXml(zip, '[Content_Types].xml', contentTypes(override('word/document.xml', 'wordprocessingml.document.main')));
  addXml(zip, '_rels/.rels', relationships('officeDocument', 'word/document.xml'));
  addXml(zip, 'word/document.xml', xmlDeclaration +
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
    lines.map(line => '<w:p><w:r><w:t xml:space="preserve">' +
      xml(line).replace(/\t/g, '</w:t><w:tab/><w:t xml:space="preserve">') + '</w:t></w:r></w:p>').join('') +
    '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>' +
    '</w:sectPr></w:body></w:document>');
  return zip;
}

function spreadsheetFile(lines: string[]): JSZip {
  const zip: JSZip = new JSZip();
  addXml(zip, '[Content_Types].xml', contentTypes(override('xl/workbook.xml', 'spreadsheetml.sheet.main') +
    override('xl/worksheets/sheet1.xml', 'spreadsheetml.worksheet')));
  addXml(zip, '_rels/.rels', relationships('officeDocument', 'xl/workbook.xml'));
  addXml(zip, 'xl/_rels/workbook.xml.rels', relationships('worksheet', 'worksheets/sheet1.xml'));
  addXml(zip, 'xl/workbook.xml', xmlDeclaration +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' + officeRelationship.slice(0, -1) +
    '"><sheets><sheet name="Sample" sheetId="1" r:id="rId1"/></sheets></workbook>');
  const rows: string[] = lines.map((line, index) => {
    if (line.length > 32767) { throw new Error('Sample XLSX cells cannot exceed 32,767 characters. Shorten the label/value or use DOCX or TXT.'); }
    // Excel interprets these sequences even in inline strings; escape the literal underscore.
    const escaped: string = line.replace(/_x[0-9a-f]{4}_/gi, match => '_x005F_' + match.slice(1));
    const row: number = index + 1;
    return '<row r="' + row + '"><c r="A' + row + '" t="inlineStr"><is><t xml:space="preserve">' +
      xml(escaped) + '</t></is></c></row>';
  });
  addXml(zip, 'xl/worksheets/sheet1.xml', xmlDeclaration +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' +
    rows.join('') + '</sheetData></worksheet>');
  return zip;
}

function pdfFile(lines: string[]): Uint8Array {
  const wrapped: string[] = [];
  lines.forEach(line => {
    if (/[^\x09\x20-\x7e]/.test(line)) {
      throw new Error('PDF samples support ASCII text only. Use DOCX, XLSX or TXT for Unicode text, or remove non-ASCII characters.');
    }
    const expanded: string = line.replace(/\t/g, '    ');
    if (!expanded.length) { wrapped.push(''); }
    for (let index: number = 0; index < expanded.length; index += 90) { wrapped.push(expanded.slice(index, index + 90)); }
  });
  const pages: number = Math.ceil(wrapped.length / 60);
  const kids: string[] = [];
  for (let page: number = 0; page < pages; page++) { kids.push((4 + page * 2) + ' 0 R'); }
  const objects: string[] = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Count ' + pages + ' /Kids [' + kids.join(' ') + '] >>',
    '<< /Type /Font /Subtype /Type1 /BaseFont /Courier >>'
  ];
  for (let page: number = 0; page < pages; page++) {
    const stream: string = 'BT\n/F1 10 Tf\n12 TL\n36 756 Td\n' +
      wrapped.slice(page * 60, (page + 1) * 60).map(line =>
        '(' + line.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)') + ') Tj\nT*').join('\n') + '\nET\n';
    objects.push('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 3 0 R >> >> /Contents ' +
      (5 + page * 2) + ' 0 R >>');
    objects.push('<< /Length ' + stream.length + ' >>\nstream\n' + stream + 'endstream');
  }
  let result: string = '%PDF-1.4\n';
  const offsets: number[] = [0];
  objects.forEach((object, index) => {
    offsets.push(result.length);
    result += (index + 1) + ' 0 obj\n' + object + '\nendobj\n';
  });
  const xref: number = result.length;
  result += 'xref\n0 ' + offsets.length + '\n0000000000 65535 f \n' +
    offsets.slice(1).map(offset => ('0000000000' + offset).slice(-10) + ' 00000 n \n').join('') +
    'trailer\n<< /Size ' + offsets.length + ' /Root 1 0 R >>\nstartxref\n' + xref + '\n%%EOF\n';
  return utf8(result);
}

export async function generateSampleFile(path: string, values: { [label: string]: string }, includeValues: boolean): Promise<Uint8Array> {
  const modern: string = modernSamplePath(path);
  const lines: string[] = contentLines(modern, values, includeValues);
  const extension: string = modern.slice(modern.lastIndexOf('.') + 1).toLowerCase();
  if (extension === 'txt') { return utf8(lines.join('\n') + '\n'); }
  if (extension === 'pdf') { return pdfFile(lines); }
  const zip: JSZip = extension === 'docx' ? wordFile(lines) : spreadsheetFile(lines);
  return zip.generateAsync({ type: 'uint8array', compression: 'STORE', platform: 'DOS' });
}

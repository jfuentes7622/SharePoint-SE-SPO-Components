import { RunReport } from './SharePointStore';

export type RunReportFormat = 'csv' | 'json' | 'html';
export interface RunReportExport { name: string; type: string; content: string; }
export interface RunReportLabels { [key: string]: string; }

function text(value: string): string { return value === undefined ? '' : String(value); }
function escapeHtml(value: string): string {
  return text(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
}
function csvCell(value: string): string {
  let cell = text(value);
  // Quoting alone does not stop spreadsheet formula evaluation.
  if (/^[\s\u0000-\u001f]*[=+\-@]/.test(cell) || /^[\t\r\n]/.test(cell)) { cell = '\'' + cell; }
  return '"' + cell.replace(/"/g, '""') + '"';
}

export function exportRunReport(report: RunReport, format: RunReportFormat, labels: RunReportLabels): RunReportExport {
  const name = 'run-' + (report.id || 'report').replace(/[^a-zA-Z0-9_-]/g, '_').substr(0, 100) + '.' + format;
  const json = JSON.stringify(report, undefined, 2);
  if (format === 'json') { return { name, type: 'application/json;charset=utf-8', content: json }; }
  const metadata = [
    ['id', report.id], ['solutionId', report.solutionId], ['releaseId', report.releaseId],
    ['target', report.target], ['source', report.source], ['sourceVersion', report.sourceVersion],
    ['componentVersion', report.componentVersion], ['operationKind', report.operationKind],
    ['environment', report.environment], ['started', report.started], ['finished', report.finished],
    ['status', report.status], ['error', report.error], ['parentRunId', report.parentRunId]
  ];
  if (format === 'csv') {
    const header = metadata.map(pair => labels[pair[0]] || pair[0]).concat([
      labels.recordType, labels.key, labels.operation, labels.status, labels.error
    ]);
    const values = metadata.map(pair => pair[1]);
    const rows: string[][] = [header, values.concat(['run', '', '', report.status, report.error])];
    (report.operations || []).forEach(operation => rows.push(values.concat([
      'operation', operation.key, operation.label, operation.status, operation.error
    ])));
    (report.warnings || []).forEach(warning => rows.push(values.concat(['warning', '', warning, '', ''])));
    if (report.solutionSecurity && report.solutionSecurity.result) {
      report.solutionSecurity.result.operations.forEach(operation => rows.push(values.concat([
        'security', operation.path, operation.action, operation.status, operation.error
      ])));
    }
    return { name, type: 'text/csv;charset=utf-8', content: '\uFEFF' + rows.map(row => row.map(csvCell).join(',')).join('\r\n') + '\r\n' };
  }
  const metadataRows = metadata.map(pair => '<tr><th scope="row">' + escapeHtml(labels[pair[0]] || pair[0]) +
    '</th><td>' + escapeHtml(pair[1]) + '</td></tr>').join('');
  const operations = (report.operations || []).map(operation => '<tr><td>' + escapeHtml(operation.key) +
    '</td><td>' + escapeHtml(operation.label) + '</td><td>' + escapeHtml(operation.status) +
    '</td><td>' + escapeHtml(operation.error) + '</td></tr>').join('');
  const warnings = (report.warnings || []).map(warning => '<li>' + escapeHtml(warning) + '</li>').join('');
  const content = '<!doctype html><html><head><meta charset="utf-8">' +
    '<meta http-equiv="Content-Security-Policy" content="default-src \'none\'; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'">' +
    '<meta name="viewport" content="width=device-width, initial-scale=1"><title>' + escapeHtml(labels.title) +
    ' - ' + escapeHtml(report.id) + '</title><style>' +
    'body{font:15px/1.5 system-ui,sans-serif;color:#172b3a;background:#fff;margin:2rem auto;padding:0 1rem;max-width:1100px}' +
    'h1,h2{color:#123d5c}table{border-collapse:collapse;width:100%;margin:1rem 0;table-layout:fixed}' +
    'th,td{border:1px solid #ccd5dc;padding:.6rem;text-align:left;vertical-align:top;overflow-wrap:break-word}' +
    'th{background:#edf3f7}tbody tr:nth-child(even){background:#f8fafc}pre{white-space:pre-wrap;overflow-wrap:break-word;' +
    'background:#f4f6f8;padding:1rem;border:1px solid #ccd5dc}section{margin:2rem 0}' +
    '@media print{body{margin:0;max-width:none}thead{display:table-header-group}tr{break-inside:avoid}}' +
    '</style></head><body><h1>' + escapeHtml(labels.title) + '</h1><p>' + escapeHtml(report.id) +
    '</p><section><h2>' + escapeHtml(labels.metadata) + '</h2><table><tbody>' + metadataRows +
    '</tbody></table></section><section><h2>' + escapeHtml(labels.operations) + '</h2><table><thead><tr>' +
    [labels.key, labels.operation, labels.status, labels.error].map(label => '<th scope="col">' + escapeHtml(label) + '</th>').join('') +
    '</tr></thead><tbody>' + operations + '</tbody></table>' + (warnings ? '<ul>' + warnings + '</ul>' : '') +
    '</section><section><h2>' + escapeHtml(labels.fullReport) + '</h2><pre>' + escapeHtml(json) +
    '</pre></section></body></html>';
  return { name, type: 'text/html;charset=utf-8', content };
}

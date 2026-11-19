import { MigrationAudit } from './migrationModel';
import { MigrationAuditResult } from './MigrationRestore';

export interface ContentMetadataTransport {
  user(login: string): Promise<string>;
  write(values: { FieldName: string; FieldValue: string }[]): Promise<{ FieldName: string; HasException: boolean; ErrorMessage?: string }[]>;
  read(warn: (message: string) => void): Promise<{ [field: string]: string }>;
}
export async function preserveContentMetadata(audit: MigrationAudit, key: string, itemId: number, verifyOnly: boolean,
  transport: ContentMetadataTransport): Promise<MigrationAuditResult> {
  const result: MigrationAuditResult = { key, itemId, status: 'Completed', requested: {}, actual: {}, warnings: audit.warnings.slice() };
  const values: { FieldName: string; FieldValue: string }[] = [];
  for (const pair of [{ source: 'author', field: 'Author' }, { source: 'editor', field: 'Editor' }]) {
    const login = audit[pair.source as 'author' | 'editor'];
    if (!login) { continue; }
    result.requested[pair.field] = login;
    try {
      const destination = await transport.user(login);
      if (!destination || destination.toLowerCase() !== login.toLowerCase()) { throw new Error('No matching existing destination account.'); }
      values.push({ FieldName: pair.field, FieldValue: JSON.stringify([{ Key: destination }]) });
    } catch (error) {
      console.error('[SolutionInfrastructure] Optional metadata account resolution failed.', error);
      result.warnings.push(pair.field + ': account could not be resolved; destination identity retained.');
    }
  }
  for (const pair of [{ source: 'created', field: 'Created' }, { source: 'modified', field: 'Modified' }]) {
    const value = audit[pair.source as 'created' | 'modified'];
    if (value) { result.requested[pair.field] = value; values.push({ FieldName: pair.field, FieldValue: value }); }
  }
  if (verifyOnly) {
    result.warnings.push('Previously attempted metadata preservation was inspected without replaying a metadata write.');
  } else if (values.length) {
    try {
      let pending = values;
      for (let attempt = 0; attempt < 2 && pending.length; attempt++) {
        const response = await transport.write(pending);
        if (!Array.isArray(response) || response.length !== pending.length || pending.some(value =>
          response.filter(field => field.FieldName === value.FieldName && typeof field.HasException === 'boolean').length !== 1)) {
          throw new Error('SharePoint returned unverifiable field-level preservation results.');
        }
        const rejected = response.filter(field => field.HasException);
        rejected.forEach(field => result.warnings.push(field.FieldName + ': SharePoint rejected preservation; destination value retained.'));
        // A validation rejection can prevent the entire form update; retry only the explicitly accepted subset.
        pending = attempt === 0 && rejected.length ? pending.filter(value => !rejected.some(field => field.FieldName === value.FieldName)) : [];
      }
    } catch (error) {
      console.error('[SolutionInfrastructure] Optional metadata preservation failed or is uncertain; no blind retry was attempted.', error);
      result.warnings.push('Metadata write failed or was uncertain. Actual destination values were checked where available; content copying was not blocked.');
    }
  }
  try {
    result.actual = await transport.read(message => result.warnings.push(message));
    Object.keys(result.requested).forEach(field => {
      const expected = result.requested[field]; const actual = result.actual[field];
      const matches = field === 'Created' || field === 'Modified' ? !!actual && Date.parse(actual) === Date.parse(expected) :
        !!actual && actual.toLowerCase() === expected.toLowerCase();
      if (!matches) { result.warnings.push(field + ': original value was not verified as preserved; see requested and actual metadata.'); }
    });
  } catch (error) {
    console.error('[SolutionInfrastructure] Optional metadata preservation could not be verified.', error);
    result.warnings.push('Destination metadata could not be reread. Preservation is unverified, not reported as successful.');
  }
  return result;
}

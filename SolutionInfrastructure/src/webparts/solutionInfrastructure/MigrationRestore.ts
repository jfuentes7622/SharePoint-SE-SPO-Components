import { sha256 } from 'js-sha256';
import { clone, dataFields, SolutionDefinition } from './engine';
import { MigrationManifest, MigrationRow, MigrationValue } from './migrationModel';

export interface MigrationIdentity { id: number; login: string; kind: 'user' | 'group'; name: string; }
export interface MigrationMapping { [source: string]: MigrationIdentity; }
export interface MigrationContainer {
  resourceId: string; listId: string; root: string; entityType: string; markerId: string; markerExists: boolean; fingerprint: string;
}
export interface MigrationReview {
  archiveHash: string; manifest: string; definition: string; target: string; releaseId: string;
  mappings: MigrationMapping; containers: MigrationContainer[]; urlMappings: { source: string; destination: string }[];
  security: string; blockers: string[]; fingerprint: string;
}
export interface MigrationStep { key: string; status: 'Pending' | 'Executing' | 'Succeeded'; itemId: number; }
export interface MigrationJournal {
  audit?: MigrationAuditResult[];
  formatVersion: number; archiveHash: string; review: MigrationReview; steps: MigrationStep[]; completed: boolean;
}
export interface MigrationAuditResult {
  key: string; itemId: number; status: 'Executing' | 'Completed';
  requested: { [field: string]: string }; actual: { [field: string]: string }; warnings: string[];
}
export interface MigrationRestoreTransport {
  audit?(container: MigrationContainer, row: MigrationRow, itemId: number, verifyOnly: boolean): Promise<MigrationAuditResult>;
  save(journal: MigrationJournal): Promise<void>;
  guard(): Promise<void>;
  marker(container: MigrationContainer, verifyOnly: boolean): Promise<void>;
  find(container: MigrationContainer, row: MigrationRow, marker: string): Promise<number>;
  create(container: MigrationContainer, row: MigrationRow, marker: string, values: { [field: string]: Object }): Promise<void>;
  verify(container: MigrationContainer, row: MigrationRow, marker: string, values: { [field: string]: Object }): Promise<number>;
  attachment(container: MigrationContainer, itemId: number, fileId: string, verifyOnly: boolean): Promise<boolean>;
}
export function migrationReviewFingerprint(review: MigrationReview): string {
  const copy = clone(review); delete copy.fingerprint; return sha256(JSON.stringify(copy));
}
export function migrationMarkerId(solutionId: string, resourceId: string): string {
  const hash = sha256('SolutionInfrastructure migration marker:' + solutionId + ':' + resourceId);
  return hash.slice(0, 8) + '-' + hash.slice(8, 12) + '-4' + hash.slice(13, 16) + '-a' + hash.slice(17, 20) + '-' + hash.slice(20, 32);
}
export function migrationRowMarker(archiveHash: string, resourceId: string, sourceId: number): string {
  return sha256(archiveHash + ':' + resourceId + ':' + sourceId);
}
export function migrationRows(manifest: MigrationManifest): { resourceId: string; row: MigrationRow }[] {
  const pending: { resourceId: string; row: MigrationRow }[] = [];
  manifest.resources.forEach(resource => resource.rows.forEach(row => pending.push({ resourceId: resource.resourceId, row })));
  const result: { resourceId: string; row: MigrationRow }[] = [];
  while (pending.length) {
    const index = pending.map(entry => {
      const parent = entry.row.path.indexOf('/') >= 0 ? entry.row.path.slice(0, entry.row.path.lastIndexOf('/')) : '';
      return (!parent || result.some(done => done.resourceId === entry.resourceId && done.row.kind === 'folder' && done.row.path === parent)) &&
        Object.keys(entry.row.values).every(id => {
          const value = entry.row.values[id] as { lookup?: { resourceId: string; sourceId: number } };
          return !value || !value.lookup || result.some(done => done.resourceId === value.lookup.resourceId && done.row.sourceId === value.lookup.sourceId);
        });
    }).indexOf(true);
    if (index < 0) { throw new Error('Migration has cyclic lookup/folder dependencies. A complete restore cannot create required references safely.'); }
    result.push(pending.splice(index, 1)[0]);
  }
  return result;
}
export function migrationNativeValues(solution: SolutionDefinition, resourceId: string, row: MigrationRow,
  mappings: MigrationMapping, ids: { [source: string]: number }, urlMappings: { source: string; destination: string }[] = []): { [field: string]: Object } {
  const result: { [field: string]: Object } = {};
  const fields = dataFields(solution.resources.filter(resource => resource.id === resourceId)[0]);
  Object.keys(row.values).forEach(id => {
    const field = fields.filter(candidate => candidate.id === id)[0];
    const value: MigrationValue = row.values[id];
    const object = value as { clear?: boolean; lookup?: { resourceId: string; sourceId: number }; principals?: string[]; url?: string; description?: string };
    const name = field.internalName + (field.type === 'Lookup' || field.type === 'User' ? 'Id' : '');
    if (object && object.clear) {
      // JSON null is required by SharePoint to clear a writable field.
      result[name] = field.type === 'MultiChoice' ? { __metadata: { type: 'Collection(Edm.String)' }, results: [] } : JSON.parse('null');
    } else if (object && object.lookup) {
      const target = ids[object.lookup.resourceId + ':' + object.lookup.sourceId];
      if (!target) { throw new Error('A source lookup has no verified destination identity.'); }
      result[name] = target;
    } else if (object && object.principals) {
      const mapped = mappings[object.principals[0]];
      if (!mapped) { throw new Error('A source user/group has no explicitly reviewed destination mapping.'); }
      result[name] = mapped.id;
    } else if (field.type === 'MultiChoice') { result[name] = { __metadata: { type: 'Collection(Edm.String)' }, results: value }; } else if (
      field.type === 'URL') {
      const mapped = urlMappings.filter(mapping => object.url === mapping.source ||
        object.url.indexOf(mapping.source + '/') === 0).sort((left, right) => right.source.length - left.source.length)[0];
      result[name] = { __metadata: { type: 'SP.FieldUrlValue' },
        Url: mapped ? mapped.destination + object.url.slice(mapped.source.length) : object.url, Description: object.description };
    } else {
      result[name] = value;
    }
  });
  return result;
}
export function newMigrationJournal(review: MigrationReview, manifest: MigrationManifest): MigrationJournal {
  if (review.fingerprint !== migrationReviewFingerprint(review) || review.blockers.length) { throw new Error('Review every migration blocker before execution.'); }
  return { formatVersion: 1, archiveHash: review.archiveHash, review: clone(review), completed: false,
    steps: review.containers.map(container => ({ key: 'marker:' + container.resourceId, status: 'Pending' as 'Pending', itemId: 0 }))
      .concat(migrationRows(manifest).map(entry => ({ key: 'row:' + entry.resourceId + ':' + entry.row.sourceId, status: 'Pending' as 'Pending', itemId: 0 })))
      .concat(manifest.files.filter(file => file.kind === 'attachment').map(file => ({ key: 'attachment:' + file.id, status: 'Pending' as 'Pending', itemId: 0 }))) };
}
export async function restoreMigration(solution: SolutionDefinition, manifest: MigrationManifest, journal: MigrationJournal,
  transport: MigrationRestoreTransport): Promise<void> {
  const review = journal.review;
  if (journal.formatVersion !== 1 || journal.archiveHash !== review.archiveHash || review.manifest !== manifest.fingerprint ||
    review.fingerprint !== migrationReviewFingerprint(review) || review.definition !== sha256(JSON.stringify(solution)) || review.blockers.length) {
    throw new Error('Migration recovery identity or review fingerprint changed.');
  }
  const expected = newMigrationJournal(review, manifest);
  if (journal.steps.length !== expected.steps.length || journal.steps.some((step, index) => step.key !== expected.steps[index].key ||
    ['Pending', 'Executing', 'Succeeded'].indexOf(step.status) < 0 || !isFinite(step.itemId) || step.itemId < 0 || Math.floor(step.itemId) !== step.itemId)) {
    throw new Error('Migration journal operation identities are invalid.');
  }
  const run = async (step: MigrationStep, verify: () => Promise<number>, write: () => Promise<void>): Promise<void> => {
    await transport.guard();
    if (step.status !== 'Pending') {
      const verifiedId = await verify();
      if (!verifiedId || step.itemId && step.itemId !== verifiedId) {
        throw new Error('Uncertain or changed migration write: ' + step.key + '. No create was retried. Inspect the retained journal and destination.');
      }
      step.itemId = verifiedId; step.status = 'Succeeded'; await transport.save(journal); return;
    }
    step.status = 'Executing'; await transport.save(journal);
    await write();
    const id = await verify();
    if (!id) { throw new Error('Migration write could not be verified: ' + step.key); }
    step.itemId = id; step.status = 'Succeeded'; await transport.save(journal);
  };
  for (const container of review.containers) {
    const step = journal.steps.filter(candidate => candidate.key === 'marker:' + container.resourceId)[0];
    await run(step, async () => { await transport.marker(container, true); return 1; }, () => transport.marker(container, false));
  }
  const ids: { [source: string]: number } = {};
  for (const entry of migrationRows(manifest)) {
    const container = review.containers.filter(candidate => candidate.resourceId === entry.resourceId)[0];
    const marker = migrationRowMarker(review.archiveHash, entry.resourceId, entry.row.sourceId);
    const values = migrationNativeValues(solution, entry.resourceId, entry.row, review.mappings, ids, review.urlMappings);
    const step = journal.steps.filter(candidate => candidate.key === 'row:' + entry.resourceId + ':' + entry.row.sourceId)[0];
    await run(step, () => transport.verify(container, entry.row, marker, values), async () => {
      if (await transport.find(container, entry.row, marker)) { throw new Error('Destination collision before row creation. No existing row was overwritten.'); }
      await transport.create(container, entry.row, marker, values);
    });
    ids[entry.resourceId + ':' + entry.row.sourceId] = step.itemId;
  }
  for (const file of manifest.files.filter(candidate => candidate.kind === 'attachment')) {
    const container = review.containers.filter(candidate => candidate.resourceId === file.resourceId)[0];
    const step = journal.steps.filter(candidate => candidate.key === 'attachment:' + file.id)[0];
    const id = ids[file.resourceId + ':' + file.sourceItemId];
    await run(step, async () => await transport.attachment(container, id, file.id, true) ? id : 0,
      async () => { await transport.attachment(container, id, file.id, false); });
  }
  const auditEntries = migrationRows(manifest).filter(candidate => !!candidate.row.audit);
  if (journal.audit !== undefined && (!Array.isArray(journal.audit) || journal.audit.some((candidate, index) =>
    !candidate || ['Executing', 'Completed'].indexOf(candidate.status) < 0 ||
    journal.audit.some((other, before) => before < index && other.key === candidate.key) ||
    !auditEntries.some(entry => candidate.key === entry.resourceId + ':' + entry.row.sourceId) ||
    candidate.itemId !== ids[candidate.key] || !Array.isArray(candidate.warnings)))) {
    throw new Error('Metadata-preservation recovery records are invalid.');
  }
  for (const entry of auditEntries) {
    if (!transport.audit) { throw new Error('Optional metadata preservation requires the deployment-content transport.'); }
    const key = entry.resourceId + ':' + entry.row.sourceId;
    journal.audit = journal.audit || [];
    let result = journal.audit.filter(candidate => candidate.key === key)[0];
    if (result && result.itemId !== ids[key]) { throw new Error('Metadata-preservation target identity changed.'); }
    await transport.guard();
    const verifyOnly = !!result;
    if (!result) {
      result = { key, itemId: ids[key], status: 'Executing', requested: {}, actual: {}, warnings: [] };
      journal.audit.push(result); await transport.save(journal);
    }
    const container = review.containers.filter(candidate => candidate.resourceId === entry.resourceId)[0];
    const completed = await transport.audit(container, entry.row, ids[key], verifyOnly);
    if (!completed || completed.key !== key || completed.itemId !== ids[key] || completed.status !== 'Completed' ||
      !Array.isArray(completed.warnings)) { throw new Error('Metadata-preservation result identity is invalid.'); }
    journal.audit[journal.audit.indexOf(result)] = completed;
    await transport.save(journal);
  }
  journal.completed = true; await transport.save(journal);
}

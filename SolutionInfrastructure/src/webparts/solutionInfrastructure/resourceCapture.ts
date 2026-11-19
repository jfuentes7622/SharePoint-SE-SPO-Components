import { Binding, LiveResource, ResourceDefinition, SolutionDefinition, clone, equal, inventoryReviewShape, validateSolution, isManagedColumnId } from './engine';
import { sha256 } from 'js-sha256';

export interface CaptureRegistration {
  resourceId: string; listId: string; target: string; sourceFingerprint: string; binding: Binding; original?: Binding;
}
export interface ResourceCaptureReview {
  targetScope?: string;
  base: SolutionDefinition; bindings: Binding[]; definition: SolutionDefinition; registrations: CaptureRegistration[];
  systemColumns?: { title: string; columns: string[] }[];
  warnings: string[]; blockers: string[]; changes: { label: string; before: string; after: string }[]; fingerprint: string;
}
export function captureSourceFingerprint(live: LiveResource): string {
  const schema = clone(live); delete schema.itemCount;
  return sha256(JSON.stringify(inventoryReviewShape([schema])));
}
export function captureReviewFingerprint(review: ResourceCaptureReview): string {
  const copy = clone(review); delete copy.fingerprint; return sha256(JSON.stringify(copy));
}
export function captureBindings(bindings: Binding[], captures: CaptureRegistration[], inventory: LiveResource[], target: string): Binding[] {
  const result = clone(bindings);
  captures.forEach(capture => {
    const actual = inventory.filter(list => list.id.toLowerCase() === capture.listId.toLowerCase())[0];
    const existing = result.filter(binding => binding.resourceId === capture.resourceId)[0];
    if (capture.target !== target || !actual || actual.managerStorage || actual.description.indexOf('[SPS-SIM:') === 0 ||
        capture.original && (capture.original.resourceId !== capture.resourceId || capture.original.listId.toLowerCase() !== capture.listId.toLowerCase()) ||
        capture.sourceFingerprint !== captureSourceFingerprint(actual) ||
        !equal(existing, capture.original) && !equal(existing, capture.binding) ||
        result.some(binding => binding.resourceId !== capture.resourceId && binding.listId.toLowerCase() === capture.listId.toLowerCase())) {
      throw new Error('Captured list/library identity, schema or registration changed. Recapture and review before Apply: ' + capture.resourceId);
    }
    if (new URL(capture.binding.url, target + '/').pathname.toLowerCase() !== actual.url.toLowerCase() ||
        Object.keys(capture.binding.fields).some(id => !actual.fields.some(field =>
          field.id.toLowerCase() === capture.binding.fields[id].id.toLowerCase() &&
          field.internalName === capture.binding.fields[id].name && !field.protected)) ||
        Object.keys(capture.binding.views).some(id => !actual.views.some(view =>
          view.id.toLowerCase() === capture.binding.views[id].id.toLowerCase() && view.title === capture.binding.views[id].name))) {
      throw new Error('Captured field/view mappings do not match the reviewed native container.');
    }
    if (existing) { result[result.indexOf(existing)] = clone(capture.binding); } else { result.push(clone(capture.binding)); }
  });
  return result;
}
export function mergeCapturedResource(original: ResourceDefinition, captured: ResourceDefinition, live: LiveResource, binding?: Binding): ResourceDefinition {
  const result = clone(captured);
  if (!original) { return result; }
  if (original.management) { result.management = clone(original.management); } else { delete result.management; }
  if (original.contentSource) { result.contentSource = clone(original.contentSource); }
  if (original.includeData !== undefined) { result.includeData = original.includeData; }
  if (original.preserveMetadata !== undefined) { result.preserveMetadata = original.preserveMetadata; }
  result.id = original.id;
  result.fields.forEach(field => {
    const native = live.fields.filter(value => value.internalName === field.internalName)[0];
    const previous = original.fields.filter(value => binding && binding.fields[value.id] &&
      binding.fields[value.id].id.toLowerCase() === native.id.toLowerCase())[0] ||
      original.fields.filter(value => value.internalName === field.internalName)[0];
    if (previous) { field.id = previous.id; }
  });
  result.views.forEach(view => {
    const native = live.views.filter(value => value.title === view.title)[0];
    const previous = original.views.filter(value => binding && binding.views[value.id] &&
      binding.views[value.id].id.toLowerCase() === native.id.toLowerCase())[0] ||
      original.views.filter(value => value.title === view.title)[0];
    if (previous) { view.id = previous.id; }
  });
  return result;
}
export function captureRegistration(resource: ResourceDefinition, live: LiveResource, target: string, original?: Binding): CaptureRegistration {
  const binding: Binding = { resourceId: resource.id, listId: live.id, url: resource.url, fields: {}, views: {} };
  resource.fields.forEach(field => {
    const actual = live.fields.filter(value => value.internalName === field.internalName)[0];
    if (!actual || actual.protected || actual.type !== field.type) { throw new Error('Captured column identity is unsupported: ' + field.internalName); }
    binding.fields[field.id] = { id: actual.id, name: actual.internalName };
  });
  if (original) {
    Object.keys(original.fields).filter(isManagedColumnId).forEach(key => {
      const field = original.fields[key];
      if (live.fields.some(actual => actual.id.toLowerCase() === field.id.toLowerCase() &&
          actual.internalName === field.name && !actual.protected)) { binding.fields[key] = clone(field); }
    });
  }
  resource.views.forEach(view => {
    const actual = live.views.filter(value => value.title === view.title)[0];
    if (!actual) { throw new Error('Captured view identity is missing: ' + view.title); }
    binding.views[view.id] = { id: actual.id, name: actual.title };
  });
  return { resourceId: resource.id, listId: live.id, target, sourceFingerprint: captureSourceFingerprint(live),
    binding, ...(original ? { original: clone(original) } : {}) };
}
export function captureChanges(before: ResourceDefinition, after: ResourceDefinition): { label: string; before: string; after: string }[] {
  const changes: { label: string; before: string; after: string }[] = [];
  const add = (label: string, oldValue: Object, newValue: Object): void => {
    if (!equal(oldValue, newValue)) { changes.push({ label, before: oldValue === undefined ? '' : JSON.stringify(oldValue),
      after: newValue === undefined ? '' : JSON.stringify(newValue) }); }
  };
  if (!before) { add(after.name, undefined, after); return changes; }
  const settings: (keyof ResourceDefinition)[] = ['name', 'titleOverride', 'url', 'description', 'versioning', 'builtInOverrides', 'itemPrivacy',
    'includeData', 'preserveMetadata', 'contentSource'];
  settings.forEach(key => add(after.name + '/' + key, before[key], after[key]));
  (['fields', 'views'] as ('fields' | 'views')[]).forEach(kind => {
    const oldObjects: { id: string; title?: string; internalName?: string }[] = before[kind];
    const newObjects: { id: string; title?: string; internalName?: string }[] = after[kind];
    oldObjects.forEach(value => add(after.name + '/' + kind + '/' + (value.internalName || value.title || value.id),
      value, newObjects.filter(next => next.id === value.id)[0]));
    newObjects.filter(value => !oldObjects.some(previous => previous.id === value.id)).forEach(value =>
      add(after.name + '/' + kind + '/' + (value.internalName || value.title || value.id), undefined, value));
  });
  return changes;
}
export function captureDependencyBlockers(before: SolutionDefinition, after: SolutionDefinition): string[] {
  const blockers: string[] = [];
  try { validateSolution(after); } catch (error) { blockers.push(error.message); }
  before.pages.forEach(page => {
    if (!page.snapshot) { return; }
    page.snapshot.resources.forEach(source => {
      const resource = after.resources.filter(value => value.id === source.resourceId)[0];
      if (resource && Object.keys(source.views).some(id => !resource.views.some(view => view.id === id))) {
        blockers.push('Recapture would remove a view referenced by page ' + page.title + '. Update its page mapping first.');
      }
    });
  });
  return blockers;
}

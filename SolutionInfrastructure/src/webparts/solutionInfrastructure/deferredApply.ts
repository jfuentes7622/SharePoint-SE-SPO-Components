import { Binding, Plan, PlanIssue, SolutionDefinition, LiveResource, clone, inventoryReviewShape } from './engine';
import { ColumnCopyReview, ColumnRecreationReview } from './columnResolution';
import { sha256 } from 'js-sha256';
import { CaptureRegistration } from './resourceCapture';

export type DeferredResolutionAction = 'keep' | 'registration' | 'missing' | 'adopt' | 'replace' | 'recreate' | 'capture';
export interface DeferredResolution {
  issue: PlanIssue; action: DeferredResolutionAction; baseFingerprint: string; fingerprint: string;
  copy?: ColumnCopyReview; recreation?: ColumnRecreationReview; writersPaused?: boolean;
  capture?: CaptureRegistration;
}
export interface ApplyLease { token: string; expectedDefinition: SolutionDefinition; targetFingerprint?: string; }
export interface DeferredApplyJournal {
  baseFingerprint: string; baseReleaseId?: string; choices: { issueKey: string; label: string; action: DeferredResolutionAction; fingerprint: string }[];
  childRuns: string[]; needsPublish: boolean;
}
export function resolutionFingerprint(resolution: DeferredResolution): string {
  const value = clone(resolution); delete value.fingerprint; return sha256(JSON.stringify(value));
}
export function validateDeferredResolutions(plan: Plan, resolutions: DeferredResolution[]): void {
  if (!Array.isArray(resolutions) || resolutions.length > 200) { throw new Error('A reviewed plan supports at most 200 staged resolutions.'); }
  resolutions.forEach((resolution, index) => {
    if (!resolution || resolution.baseFingerprint !== plan.fingerprint || resolution.fingerprint !== resolutionFingerprint(resolution) ||
        ['keep', 'registration', 'missing', 'adopt', 'replace', 'recreate', 'capture'].indexOf(resolution.action) < 0 ||
        !(plan.issues || []).some(issue => issue.key === resolution.issue.key && JSON.stringify(issue) === JSON.stringify(resolution.issue)) ||
        resolutions.slice(0, index).some(value => value.issue.key === resolution.issue.key ||
          value.issue.resourceId === resolution.issue.resourceId && value.issue.objectId === resolution.issue.objectId && value.issue.kind === resolution.issue.kind)) {
      throw new Error('Staged resolutions changed or no longer match this Compare. Review the affected rows again.');
    }
    if (resolution.action === 'replace' && (!resolution.copy || resolution.copy.blockers.length) ||
        resolution.action === 'capture' && (!resolution.capture || resolution.capture.resourceId !== resolution.issue.resourceId) ||
        resolution.action === 'recreate' && (!resolution.recreation || resolution.recreation.blockers.length || !resolution.writersPaused)) {
      throw new Error('A staged column operation is missing its dependency/data-loss review.');
    }
  });
}
export function unresolvedPlanBlockers(plan: Plan, resolutions: DeferredResolution[]): string[] {
  return plan.blockers.filter(message => {
    const issues = (plan.issues || []).filter(issue => issue.message === message);
    return !issues.length || issues.some(issue => !resolutions.some(resolution => resolution.issue.key === issue.key ||
      issue.kind === 'field' && resolution.issue.kind === 'field' && issue.resourceId === resolution.issue.resourceId &&
      issue.objectId === resolution.issue.objectId && ['keep', 'replace', 'recreate'].indexOf(resolution.action) >= 0));
  });
}
export function registrationBindings(bindings: Binding[], definition: SolutionDefinition, issue: PlanIssue, reconcileShape: boolean = false): Binding[] {
  const result = clone(bindings);
  const binding = result.filter(value => value.resourceId === issue.resourceId)[0];
  const resource = definition.resources.filter(value => value.id === issue.resourceId)[0];
  if (!binding || !resource || issue.code !== 'registration') { throw new Error('Registration requires an already solution-owned resource.'); }
  const field = resource.fields.filter(value => value.id === issue.objectId)[0];
  const view = resource.views.filter(value => value.id === issue.objectId)[0];
  if (issue.kind === 'field' && (!field || !issue.actualField || issue.actualField.protected ||
      field.internalName.toLowerCase() !== issue.actualField.internalName.toLowerCase() ||
      !reconcileShape && (field.internalName !== issue.actualField.internalName || field.type !== issue.actualField.type)) ||
      issue.kind === 'view' && !view || ['field', 'view'].indexOf(issue.kind) < 0) {
    throw new Error('The existing column differs from the definition. Review a replacement/recreation or keep its actual definition; registration alone cannot change its name/type.');
  }
  const actualId = issue.kind === 'field' ? issue.actualField.id : issue.actualId;
  const objects = issue.kind === 'field' ? binding.fields : binding.views;
  if (!actualId || objects[issue.objectId]) { throw new Error('The registration target is missing or already bound. Compare again.'); }
  Object.keys(objects).filter(key => objects[key].id.toLowerCase() === actualId.toLowerCase()).forEach(key => {
    if (issue.kind === 'field' ? resource.fields.some(value => value.id === key) : resource.views.some(value => value.id === key)) {
      throw new Error('This SharePoint object is already registered to another current definition.');
    }
    delete objects[key];
  });
  objects[issue.objectId] = { id: actualId, name: issue.kind === 'field' ? issue.actualField.internalName : view.title };
  return result;
}
export function assertResolutionInventory(before: LiveResource[], after: LiveResource[], resolution?: DeferredResolution): void {
  const normalize = (inventory: LiveResource[]): LiveResource[] => {
    const values = clone(inventory);
    if (!resolution || resolution.action !== 'replace' && resolution.action !== 'recreate') { return values; }
    const review = resolution.action === 'replace' ? resolution.copy : resolution.recreation;
    const list = values.filter(value => value.id.toLowerCase() === review.listId.toLowerCase())[0];
    if (!list) { throw new Error('The reviewed column container disappeared during Apply.'); }
    const guids = resolution.action === 'replace' ? [resolution.copy.sourceGuid, resolution.copy.targetGuid] :
      [resolution.recreation.recreation.sourceGuid, resolution.recreation.recreation.targetGuid];
    list.fields = list.fields.filter(field => !guids.some(guid => guid.toLowerCase() === field.id.toLowerCase()));
    if (resolution.action === 'recreate') {
      const ids = resolution.recreation.recreation.viewIds;
      const resource = resolution.recreation.solution.resources.filter(value => value.id === resolution.issue.resourceId)[0];
      const names = resource.views.filter(view => ids.indexOf(view.id) >= 0).map(view => view.title);
      list.views = list.views.filter(view => names.indexOf(view.title) < 0);
    }
    return values;
  };
  if (JSON.stringify(inventoryReviewShape(normalize(before))) !== JSON.stringify(inventoryReviewShape(normalize(after)))) {
    throw new Error('Unreviewed site changes appeared during Apply. Remaining operations are withheld; compare again.');
  }
}

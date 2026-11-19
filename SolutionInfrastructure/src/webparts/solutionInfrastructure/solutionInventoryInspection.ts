import { SolutionDefinition, Binding, LiveResource, PageRegistration, makePlan } from './engine';
import { AnalysisClaim, AnalysisPageObservation, AnalysisSecurityEvidence, AnalysisTarget, DependencyObservation } from './solutionAnalysis';
import { AvailablePageControl, pageInventory, pageMarkup } from './pagePortability';
import { AssetReferences, AssetFolderObservation } from './solutionAssets';

export interface CurrentWebInventoryInspection {
  solutionId: string; targetUrl: string; observedAt: string;
  registryEtag: string; draftEtag: string; captureEtag: string;
  siteId: string; webId: string;
  pages: AnalysisTarget['pages']; pageObservations: AnalysisPageObservation[];
  livePages?: PageRegistration[];
  controlCatalog?: AvailablePageControl[];
  assetReferences?: AssetReferences[];
  assetFolder?: AssetFolderObservation;
  assetObservations?: { documentId: string; url: string; state: 'verified' | 'not verified' | 'conflict'; reason: string }[];
  groupMappings: { [logicalId: string]: number };
  claims: AnalysisClaim[]; claimsComplete: boolean; security?: AnalysisSecurityEvidence;
  dependencies: DependencyObservation[]; nativeStateChanged: boolean;
  errors: string[]; exclusions: string[];
}
/** Bounded dependency checks, not another planner and not exhaustive URL/script discovery. */
export function currentWebDependencyChecks(solution: SolutionDefinition, bindings: Binding[], live: LiveResource[],
  pages: PageRegistration[], catalog: AvailablePageControl[], target: string): DependencyObservation[] {
  const checks: DependencyObservation[] = [];
  let blockers: string[] = [];
  let planError: string = '';
  let resourceIssues: { resourceId: string; message: string }[] = [];
  try {
    const plan = makePlan(solution, target, live, bindings, false);
    blockers = plan.blockers.slice();
    resourceIssues = (plan.issues || []).map(issue => ({ resourceId: issue.resourceId, message: issue.message }));
  } catch (error) { planError = error.message || String(error); }
  const add = (kind: DependencyObservation['kind'], objectId: string, failures: string[], unsupported: string[], references: string[]): void => {
    checks.push({ kind, objectId, outcome: failures.length ? 'nonconforming' : unsupported.length ? 'not verified' : 'conforming',
      observed: failures.concat(unsupported).join('; ') || 'Supported registered dependencies resolved in the current web.',
      expected: 'Resolvable supported current-web schema/page references and installed supported controls.',
      action: failures.length || unsupported.length ? 'Resolve the named dependency or obtain a supported inspection before reanalysis.' : 'No manual dependency action identified.',
      unsupported: unsupported.slice(), references: references.slice() });
  };
  add('solution', solution.id, blockers, (planError ? [planError] : []).concat(solution.prerequisites.map(value =>
    'Operator prerequisite has no machine-verifiable evidence: ' + value)), []);
  solution.resources.forEach(resource => {
    const failures = resourceIssues.filter(issue => issue.resourceId === resource.id).map(issue => issue.message);
    const unsupported: string[] = planError ? [planError] : [];
    const matches = bindings.filter(candidate => candidate.resourceId === resource.id);
    const binding = matches.length === 1 ? matches[0] : undefined;
    const actual = binding && live.filter(value => value.id.toLowerCase() === binding.listId.toLowerCase())[0];
    const references: string[] = [];
    if (!actual) { unsupported.push('Bound native resource is missing or inaccessible.'); } else {
      actual.fields.forEach(field => {
        (field.references || []).forEach(name => {
          references.push(field.internalName + ' -> ' + name);
          if (!actual.fields.some(value => value.internalName.toLowerCase() === name.toLowerCase())) { failures.push('Unresolved native schema FieldRef: ' + name); }
        });
        if (field.lookupList && !field.protected && (field.type === 'Lookup' || field.type === 'LookupMulti')) {
          const lookup = field.lookupList.replace(/[{}]/g, '').toLowerCase();
          references.push(field.internalName + ' -> list ' + field.lookupList);
          if (!bindings.some(value => value.listId.toLowerCase() === lookup)) { unsupported.push('Lookup points outside the verified solution bindings: ' + field.internalName); }
        }
      });
      actual.views.forEach(view => view.fields.concat(view.references || []).forEach(name => {
        references.push(view.title + ' -> ' + name);
        if (!actual.fields.some(value => value.internalName.toLowerCase() === name.toLowerCase())) { failures.push('Unresolved native view field: ' + view.title + '/' + name); }
      }));
    }
    add('resource', resource.id, failures, unsupported, references);
  });
  solution.pages.forEach(page => {
    const actual = pages.filter(value => value.id === page.id)[0];
    const failures: string[] = [];
    const unsupported: string[] = [];
    const references: string[] = [];
    if (!actual) { unsupported.push('Native page content is missing or inaccessible.'); } else {
      try {
        const markup = pageMarkup(actual.canvas, actual.snapshot ? actual.snapshot.layout : '');
        unsupported.push(...markup.issues);
        markup.controls.forEach(control => {
          if (!catalog) { unsupported.push('Installed control catalog is not verified: ' + control.id); } else if (!catalog.some(value =>
            value.id.toLowerCase() === control.id.toLowerCase())) { failures.push('Control is not installed: ' + control.id); }
          // A catalog entry proves availability, not that arbitrary code has no hidden dependencies.
          unsupported.push('Control-specific script/URL dependency inspection is not available for ' + control.id + '.');
        });
        pageInventory(actual, solution).forEach(control => {
          unsupported.push(...control.issues);
          control.references.forEach(reference => {
            references.push(reference.path + ' = ' + reference.value + ' (' + reference.status + ')');
            if (reference.status !== 'Confirmed') { unsupported.push('Unresolved or external captured control reference: ' + reference.value); }
          });
        });
        markup.references.forEach(reference => {
          references.push(reference);
          try {
            const url = new URL(reference, target);
            const root = new URL(target);
            const known = url.origin === root.origin && (live.some(value => bindings.some(binding =>
              binding.listId.toLowerCase() === value.id.toLowerCase()) &&
              (url.pathname.toLowerCase() === value.url.toLowerCase() || url.pathname.toLowerCase().indexOf(value.url.toLowerCase() + '/') === 0)) ||
              pages.some(value => value.serverRelativeUrl.toLowerCase() === url.pathname.toLowerCase()));
            if (!known || url.username || url.password) { unsupported.push('URL needs manual/external dependency review: ' + reference); }
          } catch (error) { unsupported.push('URL could not be inspected: ' + reference); }
        });
      } catch (error) { unsupported.push(error.message || String(error)); }
    }
    add('page', page.id, failures, unsupported, references);
  });
  return checks;
}

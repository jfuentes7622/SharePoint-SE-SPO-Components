import { Binding, SolutionDefinition, Plan, clone, equal, newId, solutionNameMatches, solutionAssets } from './engine';
import { SharePointStore, StoredSolution, RunReport } from './SharePointStore';
import { TargetContext } from './deploymentTargets';
import { DataDeploymentPlan, orderedDataSets } from './dataEngine';
import { AssetDeploymentPlan } from './solutionAssets';
import { PageDeploymentPlan } from './pagePortability';
import { SolutionSecurityReview } from './SolutionSecurityStore';
import { requiresSolutionSecurity } from './solutionSecurity';
import { sha256 } from 'js-sha256';

export interface SolutionTargetReview {
  context: TargetContext;
  infrastructure: Plan;
  assets: AssetDeploymentPlan;
  pages: PageDeploymentPlan;
  data?: DataDeploymentPlan;
  security?: SolutionSecurityReview;
  deferredData: boolean;
  included: string[];
  excluded: string[];
  blockers: string[];
  warnings: string[];
  fingerprint: string;
}
export interface SolutionDeploymentReview {
  solution: SolutionDefinition;
  defaultTargetId?: string;
  targets: SolutionTargetReview[];
  fingerprint: string;
}
export interface SolutionDeploymentApproval {
  confirmation: string;
  acknowledged: boolean;
  updatePages: boolean;
  productionSamples: boolean;
  security: boolean;
}
export interface SolutionDeploymentJournal {
  fingerprint: string;
  targets: { context: TargetContext; phases: { kind: string; status: string; runId: string; error: string }[] }[];
}
function fingerprint(value: Object): string {
  return sha256(JSON.stringify({ ...value, fingerprint: '' }));
}
function projectedBindings(solution: SolutionDefinition, bindings: Binding[]): Binding[] {
  const result = clone(bindings);
  const placeholder = '00000000-0000-0000-0000-000000000000';
  solution.resources.forEach(resource => {
    let binding = result.filter(value => value.resourceId === resource.id)[0];
    if (!binding) {
      binding = { resourceId: resource.id, listId: placeholder, url: resource.url, fields: {}, views: {} };
      result.push(binding);
    }
    resource.fields.forEach(field => {
      if (!binding.fields[field.id]) { binding.fields[field.id] = { id: placeholder, name: field.internalName }; }
    });
    resource.views.forEach(view => {
      if (!binding.views[view.id]) { binding.views[view.id] = { id: placeholder, name: view.title }; }
    });
  });
  return result;
}
async function targetReview(source: SharePointStore, rowId: number, context: TargetContext,
  solution: SolutionDefinition): Promise<SolutionTargetReview> {
  const store = await source.forTarget(context);
  const stored = await store.load(rowId);
  if (stored.runId) { throw new Error(context.label + ': finish or recover the retained run before deployment.'); }
  if (!equal(await store.release(stored), solution)) { throw new Error('The published snapshot changed. Review all selected targets again.'); }
  const infrastructure = await store.compare(stored, false);
  const assets = await store.reviewAssets(stored);
  const pending = infrastructure.operations.length > 0;
  // Projected IDs are for dependency/precondition review only. They are never executed.
  const pages = await store.validatePages(solution, pending ? projectedBindings(solution, stored.bindings) : stored.bindings);
  const data = pending ? undefined : await store.reviewData(stored);
  const security = requiresSolutionSecurity(solution) ?
    await store.reviewSolutionSecurity(stored, infrastructure, [], stored.groupMappings || {}, false) : undefined;
  const datasets = orderedDataSets(solution, context.environment);
  const result: SolutionTargetReview = {
    context: clone(context), infrastructure, assets, pages, data, security, deferredData: pending,
    included: datasets.map(value => value.name),
    excluded: (solution.dataSets || []).filter(value => value.environments.indexOf(context.environment) < 0).map(value => value.name),
    blockers: infrastructure.blockers.concat(assets.blockers, pages.blockers, data ? data.blockers : [],
      security ? security.blockers : []),
    warnings: assets.warnings.concat(pages.warnings), fingerprint: ''
  };
  const pagesRoot = new URL(context.destination.url).pathname.replace(/\/$/, '') + '/SitePages/';
  pages.pages.forEach(page => {
    if (page.url.indexOf(pagesRoot) !== 0 || page.url.slice(pagesRoot.length).indexOf('/') < 0) {
      result.blockers.push('Page ' + page.url + ' must be captured in a solution Pages folder before whole-solution deployment. No existing page was moved or renamed.');
    }
  });
  (pages.controlVersions || []).filter(finding => ['missing', 'lower', 'unverified'].indexOf(finding.status) >= 0)
    .forEach(finding => result.blockers.push(finding.message));
  if (pending && datasets.length) {
    result.warnings.push('Data changes are based on the displayed snapshot and matching keys. Their native row review runs after infrastructure is verified; any conflict stops deployment.');
  }
  result.fingerprint = fingerprint(result);
  return result;
}
export async function reviewSolutionDeployment(store: SharePointStore, stored: StoredSolution, targetIds: string[]): Promise<SolutionDeploymentReview> {
  if (!targetIds.length || targetIds.length > 50 || targetIds.some((id, index) => targetIds.indexOf(id) !== index)) {
    throw new Error('Select one or more distinct deployment targets. No targets are selected automatically.');
  }
  const latest = await store.load(stored.rowId);
  if (latest.definition.id !== stored.definition.id || latest.runId) { throw new Error('Reload the unlocked solution before reviewing deployment.'); }
  const solution = await store.release(latest);
  const saved = clone(latest.definition); saved.releaseId = '';
  const published = clone(solution); published.releaseId = '';
  if (!equal(saved, published)) { throw new Error('Publish the saved draft before reviewing whole-solution deployment.'); }
  const targets = await store.deploymentTargets(solution.id);
  const settings = await store.deploymentTargetSettings(solution.id);
  const authoring = targets.filter(value => value.id === settings.defaultTargetId)[0];
  if (settings.defaultTargetId && (!authoring || authoring.environment !== 'Dev')) {
    throw new Error('Choose a registered Dev target as the default authoring workspace. Existing environments have not been reclassified.');
  }
  const selected = targetIds.map(id => {
    const target = targets.filter(value => value.id === id)[0];
    if (!target || target.id === settings.defaultTargetId) {
      throw new Error('Choose registered deployment destinations other than the default Dev authoring target.');
    }
    return target;
  });
  const result: SolutionDeploymentReview = { solution, defaultTargetId: settings.defaultTargetId, targets: [], fingerprint: '' };
  for (const context of selected) { result.targets.push(await targetReview(store, stored.rowId, context, solution)); }
  result.fingerprint = fingerprint(result);
  return result;
}
export async function deploySolution(store: SharePointStore, stored: StoredSolution, review: SolutionDeploymentReview,
  approval: SolutionDeploymentApproval, onProgress: (report: RunReport) => void): Promise<RunReport> {
  if (review.fingerprint !== fingerprint(review) || !approval.acknowledged ||
      !solutionNameMatches(approval.confirmation, review.solution.name)) {
    throw new Error('Review the selected targets and authorize the exact published solution name before deploying.');
  }
  if (review.targets.some(value => value.blockers.length > 0)) { throw new Error('Resolve every target blocker before deploying the solution.'); }
  if (!approval.security && review.targets.some(value => !!value.security)) { throw new Error('Explicitly approve the displayed destination security changes.'); }
  if (!approval.updatePages && review.targets.some(value => value.pages.pages.some(page => page.action === 'Update'))) {
    throw new Error('Explicitly approve updates to the existing pages shown in the review.');
  }
  if (!approval.productionSamples && review.targets.some(value => value.context.environment === 'Production' &&
      orderedDataSets(review.solution, 'Production').some(dataset => dataset.purpose === 'sample' && dataset.rows.length > 0))) {
    throw new Error('Sample data in Production requires separate explicit approval.');
  }
  const fresh = await reviewSolutionDeployment(store, stored, review.targets.map(value => value.context.id));
  if (fresh.fingerprint !== review.fingerprint) { throw new Error('The snapshot, target selection or destination changed. Review the solution again.'); }
  const journal: SolutionDeploymentJournal = { fingerprint: review.fingerprint,
    targets: review.targets.map(value => ({ context: clone(value.context),
      phases: ['Infrastructure', 'Assets', 'Data', 'Pages', 'Verification'].map(kind => ({ kind, status: 'Pending', runId: '', error: '' })) })) };
  const report: RunReport = { id: newId(), solutionId: review.solution.id, releaseId: review.solution.releaseId,
    target: store.webUrl, targetContext: store.targetContext && clone(store.targetContext),
    operationKind: 'SolutionDeployment', source: 'snapshot', sourceVersion: review.solution.releaseId,
    started: new Date().toISOString(), finished: '', status: 'Running', error: '',
    warnings: ['Pages are saved as minor drafts. SharePoint publishing and approval remain separate actions.',
      'Targets and phases execute sequentially with native phase locks and recovery journals. This is not an atomic transaction.'],
    operations: [], solutionDeployment: journal };
  journal.targets.forEach(target => target.phases.forEach(phase => report.operations.push({
    key: target.context.id + ':' + phase.kind, label: target.context.label + ' | ' + target.context.destination.url + ' | ' + phase.kind,
    status: 'Pending', error: ''
  })));
  let etag = '';
  const persist = async (): Promise<void> => {
    etag = await store.writeSolutionDeploymentJournal(report, etag); onProgress(clone(report));
  };
  await persist();
  try {
    for (let index = 0; index < review.targets.length; index++) {
      const target = review.targets[index], destination = await store.forTarget(target.context);
      const current = await targetReview(store, stored.rowId, target.context, review.solution);
      if (current.fingerprint !== target.fingerprint) { throw new Error(target.context.label + ': destination changed since review.'); }
      for (const phase of journal.targets[index].phases) {
        const operation = report.operations.filter(value => value.key === target.context.id + ':' + phase.kind)[0];
        const latest = await destination.load(stored.rowId);
        if (latest.runId || !equal(await destination.release(latest), review.solution)) {
          throw new Error('The solution is locked or its published snapshot changed. Remaining phases were not started.');
        }
        phase.status = operation.status = 'Executing'; await persist();
        const progress = (child: RunReport): void => { phase.runId = child.id; onProgress(clone(report)); };
        if (phase.kind === 'Infrastructure') {
          const plan = await destination.compare(latest, false);
          if (plan.fingerprint !== target.infrastructure.fingerprint || plan.blockers.length) { throw new Error('Infrastructure changed after review.'); }
          if (plan.operations.length || target.security) {
            await destination.applyReviewedPlan(latest, plan, [], false, approval.confirmation, progress, target.security);
          }
        } else if (phase.kind === 'Assets') {
          if (solutionAssets(review.solution).length) {
            const plan = await destination.reviewAssets(latest);
            if (plan.blockers.length) { throw new Error(plan.blockers.join('\n')); }
            if (plan.assets.some(value => !value.exists)) { await destination.deployAssets(latest, plan, approval.confirmation, progress); }
          }
        } else if (phase.kind === 'Data') {
          const plan = await destination.reviewData(latest);
          if (plan.blockers.length) { throw new Error(plan.blockers.join('\n')); }
          if (!target.deferredData && target.data && plan.fingerprint !== target.data.fingerprint) { throw new Error('Data changed after review.'); }
          if (plan.operations.some(value => value.action !== 'Skip')) {
            await destination.deployData(latest, plan, approval.productionSamples, approval.confirmation, progress);
          }
        } else if (phase.kind === 'Pages') {
          if (review.solution.pages.length) {
            const plan = await destination.reviewPages(latest);
            if (plan.blockers.length) { throw new Error(plan.blockers.join('\n')); }
            if (!equal(plan.controls, target.pages.controls) || plan.pages.some(page => {
              const reviewed = target.pages.pages.filter(value => value.id === page.id)[0];
              return !reviewed || page.exists !== reviewed.exists || page.etag !== reviewed.etag;
            })) { throw new Error('Destination pages or installed controls changed since the whole-solution review. Review again before replacing page content.'); }
            if (plan.pages.some(value => value.action !== 'Unchanged')) {
              await destination.deployPages(latest, plan, approval.updatePages, approval.confirmation, progress);
            }
          }
        } else {
          const infrastructure = await destination.compare(latest, false);
          const assets = await destination.reviewAssets(latest);
          const data = await destination.reviewData(latest);
          const pages = review.solution.pages.length ? await destination.reviewPages(latest) : undefined;
          if (infrastructure.blockers.length || infrastructure.operations.length || assets.blockers.length ||
              assets.assets.some(value => !value.exists) || data.blockers.length || data.operations.some(value => value.action !== 'Skip') ||
              pages && (pages.blockers.length || pages.pages.some(value => value.action !== 'Unchanged'))) {
            throw new Error('Final verification did not confirm every solution stage. Inspect the target phase journals.');
          }
        }
        phase.status = operation.status = 'Succeeded'; await persist();
      }
    }
    if ((review.solution.powerPlatform || []).length) {
      journal.targets.forEach(target => {
        target.phases.push({ kind: 'PowerPlatform', status: 'AwaitingExternalImport', runId: '', error: '' });
        report.operations.push({ key: target.context.id + ':PowerPlatform', label: target.context.label + ' | Power Platform',
          status: 'AwaitingExternalImport', error: '' });
      });
      report.warnings.push('SharePoint stages completed. Power Platform import and runtime verification remain separate, approved operator actions in the Power Platform tab.');
      report.status = 'AwaitingPowerPlatform';
    } else { report.status = 'Succeeded'; }
    report.finished = new Date().toISOString(); await persist(); return report;
  } catch (error) {
    report.status = 'Failed'; report.finished = new Date().toISOString(); report.error = error.message || String(error);
    report.operations.forEach(operation => {
      if (operation.status === 'Executing') { operation.status = 'Uncertain'; operation.error = report.error; }
    });
    journal.targets.forEach(target => target.phases.forEach(phase => {
      if (phase.status === 'Executing') { phase.status = 'Uncertain'; phase.error = report.error; }
    }));
    console.error('[SolutionDeployment] Deployment stopped; completed phases were not rolled back.', error);
    try { await persist(); } catch (journalError) {
      console.error('[SolutionDeployment] Failure journal could not be updated.', journalError);
      throw new Error(report.error + ' Failure journal could not be updated: ' + (journalError.message || String(journalError)) +
        '. Inspect deployment ' + report.id + ' and its native phase journals before retrying.');
    }
    throw new Error(report.error + ' Deployment journal: ' + report.id + '. Remaining phases and targets were not started. Recover any retained native phase lock before reviewing again.');
  }
}

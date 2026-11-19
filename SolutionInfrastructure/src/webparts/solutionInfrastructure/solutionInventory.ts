import { SolutionDefinition, resourceTitle, solutionAssets, makePlan, Plan } from './engine';
import { pageInventory, pageMarkup, solutionAssetFolder } from './pagePortability';
import { AnalysisTarget, TargetAnalysisEvidence, AnalysisClock, SolutionAnalysis, analyzeSolution } from './solutionAnalysis';
import { ManagementStatus, managementStatus } from './solutionManagement';

export interface InventorySectionState { state: 'available' | 'not requested' | 'failed'; error?: string; }
export interface InventoryIssueSummary extends InventorySectionState { open?: number; closed?: number; bugs?: number; enhancements?: number; }
export interface InventoryDeploymentSummary {
  operationKind: string; targetId: string; outcome: string; completedAt: string; releaseId: string; runId: string;
  targetUrl?: string; environment?: string;
}
export interface SolutionInventorySource {
  definition: SolutionDefinition; draftReference: string; publishedReferences: string[];
  documentUrls?: { [documentId: string]: string };
  targets: AnalysisTarget[]; evidence: TargetAnalysisEvidence[];
  issues: InventoryIssueSummary;
  deploymentState: InventorySectionState; deployments: InventoryDeploymentSummary[];
  errors: string[]; exclusions: string[];
}
export interface InventoryLoadFailure { solutionId: string; name: string; error: string; }
export interface RegistryInventorySource {
  registryUrl: string; complete: boolean; solutions: SolutionInventorySource[]; failures: InventoryLoadFailure[];
}
export interface InventoryRow {
  section: string; solutionId: string; solutionName: string; targetId: string; targetUrl: string; environment: string;
  association: string; kind: string; logicalId: string; physicalId: string;
  originalName: string; originalUrl: string; currentName: string; currentUrl: string;
  status: string; source: string; observedAt: string; details: string;
  management: ManagementStatus | '';
  alert?: 'blocker' | 'warning';
}
export interface InventoryReport {
  registryUrl: string; scope: 'selected' | 'all'; generatedAt: string; complete: boolean;
  analyses: SolutionAnalysis[]; rows: InventoryRow[]; errors: string[]; exclusions: string[];
  liveVerification: 'included' | 'not included';
  comparisons: InventoryComparison[];
}
export type InventoryComparisonStatus = 'Found' | 'Missing' | 'Different' | 'Not Checked' | 'Unable To Verify';
export const inventoryComparisonStatuses: InventoryComparisonStatus[] = ['Found', 'Missing', 'Different', 'Not Checked', 'Unable To Verify'];
export interface InventoryComparison {
  solutionId: string; solutionName: string; targetId: string; destination: string;
  name: string; parent: string; kind: string; status: InventoryComparisonStatus; reason: string;
  currentName: string; currentUrl: string; logicalId: string; observedAt: string; details: string;
}
export function inventoryComparisonTotals(rows: InventoryComparison[]): { [status: string]: number } {
  const totals: { [status: string]: number } = {};
  inventoryComparisonStatuses.forEach(status => totals[status] = 0);
  rows.forEach(row => totals[row.status]++);
  return totals;
}
export const inventoryColumns: (keyof InventoryRow)[] = [
  'section', 'solutionId', 'solutionName', 'targetId', 'targetUrl', 'environment', 'association', 'kind', 'logicalId',
  'physicalId', 'originalName', 'originalUrl', 'currentName', 'currentUrl', 'management', 'status', 'source', 'observedAt', 'details'
];
/** Reports accessible saved definitions and explicitly supplied observations; never discovers a tenant. */
export function buildInventoryReport(source: RegistryInventorySource, selectedSolutionId: string, clock: AnalysisClock,
  includeLive: boolean = true): InventoryReport {
  const selected = !!selectedSolutionId;
  const report: InventoryReport = {
    registryUrl: source.registryUrl, scope: selected ? 'selected' : 'all', generatedAt: clock.now, complete: source.complete,
    liveVerification: includeLive ? 'included' : 'not included', analyses: [], rows: [], comparisons: [], errors: [], exclusions: [
      'Current central registry only; not tenant-wide discovery.',
      'Saved definitions and explicitly requested live observations are distinguished. Native edits require reanalysis.',
      'Inspection coverage is not management classification or proof of compliance. Management records explicit saved intent/adoption only.',
      'URL/reference inspection is limited to supported captured page/control settings and known schema references.',
      'Scripts, custom controls, external consumers and unsupported permission settings require manual review.',
      'Power Platform packages are saved metadata only; destination import, connections, permissions and runtime behavior are not verified.',
      'No document binaries, issue attachment contents, credentials or automatic native changes are included.'
    ]
  };
  if (!source.complete) { report.errors.push('Registry enumeration is incomplete; this is not a complete all-solutions inventory.'); }
  const solutions = source.solutions.filter(value => !selected || value.definition.id === selectedSolutionId);
  const failures = source.failures.filter(value => !selected || value.solutionId === selectedSolutionId);
  if (selected && !solutions.length && !failures.length) {
    report.complete = false; report.errors.push('Selected solution was not returned by the authorized registry reader.');
  }
  failures.forEach(value => { report.complete = false; report.errors.push(value.solutionId + ' (' + value.name + '): ' + value.error); });
  solutions.forEach(sourceSolution => {
    const solution = sourceSolution.definition;
    const evidence = includeLive ? sourceSolution.evidence : [];
    const analysis = analyzeSolution(solution, sourceSolution.targets, evidence, clock);
    report.analyses.push(analysis);
    const add = (section: string, values: { [key: string]: string }): void => {
      const row: InventoryRow = { section, solutionId: solution.id, solutionName: solution.name, targetId: '', targetUrl: '', environment: '',
        association: solution.id, kind: '', logicalId: '', physicalId: '', originalName: '', originalUrl: '',
        currentName: '', currentUrl: '', management: analysis.status, status: 'saved definition', source: 'saved definition', observedAt: '', details: '' };
      Object.keys(values).forEach(key => { row[key as keyof InventoryRow] = values[key]; });
      const associatedId = values.association || values.logicalId;
      const resource = solution.resources.filter(value => value.id === associatedId)[0];
      const page = solution.pages.filter(value => value.id === associatedId)[0];
      if (resource || page) { row.management = managementStatus(resource || page); }
      report.rows.push(row);
    };
    add('Solution', { logicalId: solution.id, originalName: solution.name, status: analysis.outcome,
      details: 'Purpose: ' + solution.description + '; owner: ' + solution.owner + '; lifecycle: ' + solution.lifecycle +
        '; draft: ' + sourceSolution.draftReference + '; published: ' + sourceSolution.publishedReferences.join(', ') +
        '; release: ' + solution.releaseId + '; reasons: ' + analysis.reasons.join('; ') });
    sourceSolution.targets.forEach(target => {
      const result = analysis.targets.filter(value => value.target.id === target.id)[0];
      add('Target', { targetId: target.id, targetUrl: target.url, environment: target.environment || '', logicalId: target.id,
        status: result ? result.outcome : 'inactive / not verified',
        observedAt: result ? result.observedAt : '', source: !includeLive ? 'Live Verification Not Included' :
          result ? result.evidenceState + ' observation' : 'saved configuration',
        details: 'Active: ' + target.active + '; site: ' + target.siteId + '; web: ' + target.webId + '; mapping revision: ' + target.mappingRevision });
    });
    solution.resources.forEach(resource => {
      add('Resource', { kind: resource.kind, logicalId: resource.id, originalName: resourceTitle(solution, resource), originalUrl: resource.url,
        details: 'Logical base name: ' + resource.name + '; description: ' + resource.description + '; versioning: ' + resource.versioning });
      resource.fields.forEach(field => add('Field', { kind: 'field', logicalId: field.id, association: resource.id,
        originalName: field.title, details: 'Internal name: ' + field.internalName + '; type: ' + field.type +
          '; required: ' + field.required + '; lookup resource: ' + field.lookupResourceId + '; lookup field: ' + field.lookupField }));
      resource.views.forEach(view => add('View', { kind: 'view', logicalId: view.id, association: resource.id, originalName: view.title,
        details: 'Fields: ' + view.fields.join(', ') + '; row limit: ' + view.rowLimit + '; CAML: ' + view.query }));
      (solution.dataSets || []).filter(value => value.resourceId === resource.id).forEach(data =>
        add('Dataset', { kind: 'dataset', logicalId: data.id, association: resource.id, originalName: data.name,
          details: 'Purpose: ' + data.purpose + '; environments: ' + data.environments.join(', ') + '; rows: ' + data.rows.length +
            '; key field: ' + data.keyFieldId + '; lookup datasets: ' + JSON.stringify(data.lookupDataSets) }));
    });
    solution.pages.forEach(page => {
      add('Page', { kind: 'page', logicalId: page.id, originalName: page.title, originalUrl: page.serverRelativeUrl,
        details: 'Source web: ' + page.sourceWeb + '; captured: ' + (page.capturedAt || '') +
          '; expected folder: ' + (solution.pageFolder || 'not configured') + '; declared control IDs: ' + page.componentIds.join(', ') });
      try {
        const markup = pageMarkup(page.canvas);
        markup.issues.forEach(issue => add('Unsupported dependency', { logicalId: page.id, association: page.id, status: 'not verified', details: issue }));
        markup.excludedComponentIds.forEach(id => add('Excluded page control', { physicalId: id, association: page.id,
          status: 'excluded from supported page inventory', details: 'Title-area/extension control excluded by existing portability rules.' }));
        pageInventory(page, solution).forEach((control, index) => {
          add('Control', { kind: 'control', logicalId: control.instanceId || String(index), physicalId: control.id, association: page.id,
            originalName: control.title || control.id, details: 'Data version: ' + (control.dataVersion || '') +
              '; inspection issues: ' + control.issues.join('; ') });
          control.references.forEach((reference, referenceIndex) =>
            add('Known reference', { kind: 'reference', association: page.id + '/' + (control.instanceId || String(index)),
              logicalId: String(referenceIndex), originalName: reference.configured, originalUrl: reference.value,
              status: 'saved reference: ' + reference.status, details: 'Resource: ' + reference.resourceId + '; scope: ' + reference.scope +
                '; path: ' + reference.path + '; evidence: ' + reference.evidence.map(value => value.path + '=' + value.value).join('; ') }));
        });
      } catch (error) {
        report.complete = false; add('Inspection failure', { logicalId: page.id, status: 'not verified', details: error.message || String(error) });
      }
      (page.snapshot ? page.snapshot.issues : []).forEach(issue =>
        add('Unsupported dependency', { logicalId: page.id, association: page.id, status: 'not verified', details: issue }));
      (page.snapshot ? page.snapshot.assets : []).forEach(asset =>
        add('Page asset', { association: page.id, logicalId: asset.documentId, originalUrl: asset.sourceUrl, details: 'Associated document: ' + asset.documentId }));
      (page.snapshot ? page.snapshot.resources : []).forEach(resource =>
        add('Captured resource association', { association: page.id, logicalId: resource.resourceId, physicalId: resource.listId,
          originalUrl: resource.url, details: 'Source view mappings: ' + JSON.stringify(resource.views) }));
    });
    (solution.documents || []).forEach(document => add('Document', { kind: 'document', logicalId: document.id, physicalId: document.contentId,
      originalName: document.name, originalUrl: (sourceSolution.documentUrls || {})[document.id] || '',
      details: 'Category: ' + document.category + '; description: ' + document.description +
        '; revision: ' + document.revision + '; uploaded: ' + document.uploaded + '; bytes: ' + document.size + '; SHA256: ' + document.sha256 }));
    solutionAssets(solution).forEach(asset => add('Solution Asset', { kind: 'asset', logicalId: asset.id,
      originalName: asset.name, originalUrl: asset.sourceUrl || '', status: 'saved asset / destination bytes not verified',
      details: 'Folder in each destination SiteAssets library: ' + solutionAssetFolder(solution, source.registryUrl).split('/').pop() + '; SHA256: ' + asset.sha256 +
        '; source aliases are not destination URLs; snapshot asset paths retain existing hash mapping.' }));
    (solution.powerPlatform || []).forEach(artifact => add('Power Platform', { kind: 'Power Platform', logicalId: artifact.id,
      originalName: artifact.name, status: 'saved package / runtime not checked',
      details: 'Saved native package metadata only. Destination import, connections, permissions and runtime behavior require independent native validation.' }));
    solution.prerequisites.forEach((value, index) => add('Prerequisite', { logicalId: String(index), details: value, status: 'saved dependency / not live verified' }));
    if (solution.security) {
      solution.security.groups.forEach(group => add('Portable security group', { logicalId: group.id, originalName: group.name,
        status: 'design only / not live verified', details: group.description + '; membership and owners remain destination-local.' }));
      solution.security.profiles.forEach(profile => add('Portable security profile', { logicalId: profile.id, originalName: profile.name,
        status: 'design only / not live verified', details: 'Mode: ' + profile.mode + '; default: ' +
          (profile.id === solution.security.defaultProfileId) + '; grants: ' + profile.grants.map(value => value.groupId + '=' + value.permission).join(', ') }));
      solution.security.overrides.forEach(value => add('Security association', { logicalId: value.profileId, association: value.objectId,
        kind: value.kind, status: 'design only / not live verified', details: 'Override profile: ' + value.profileId }));
    }
    sourceSolution.targets.forEach(target => {
      target.bindings.forEach(binding => {
        add('Registration mapping', { targetId: target.id, targetUrl: target.url, environment: target.environment || '',
          logicalId: binding.resourceId, physicalId: binding.listId, currentUrl: binding.url,
          status: 'saved mapping / ownership not inferred', details: 'Logical resource: ' + binding.resourceId });
        (['fields', 'views'] as ('fields' | 'views')[]).forEach(kind => Object.keys(binding[kind]).forEach(logicalId => {
          const object = binding[kind][logicalId];
          add('Native ' + kind + ' mapping', { targetId: target.id, targetUrl: target.url, environment: target.environment || '',
            logicalId, physicalId: object.id, currentName: object.name, association: binding.resourceId, status: 'saved mapping' });
        }));
      });
      target.pages.forEach(page => add('Page mapping', { targetId: target.id, targetUrl: target.url, environment: target.environment || '',
        kind: 'page', logicalId: page.pageId, physicalId: page.nativeId, currentUrl: page.url, status: 'saved mapping / ownership not inferred' }));
      (target.pendingBindings || []).forEach(binding => add('Pending capture mapping', { targetId: target.id, targetUrl: target.url,
        environment: target.environment || '', logicalId: binding.resourceId, physicalId: binding.listId, currentUrl: binding.url,
        status: 'pending capture / not registered', details: 'Read-only acquisition evidence, not native registration or ownership.' }));
    });
    analysis.targets.forEach(result => {
      const observations = evidence.filter(value => value.solutionId === solution.id && value.targetId === result.target.id);
      if (result.evidenceState !== 'current' || result.findings.some(value => value.outcome === 'not verified')) { report.complete = false; }
      const observed = observations.length === 1 ? observations[0] : undefined;
      if (observed) {
        if (observed.errors.length) { report.complete = false; }
        observed.exclusions.forEach(value => report.exclusions.push(solution.id + '/' + result.target.id + ': ' + value));
        (observed.assetObservations || []).forEach(asset => add('Observed Asset', {
          targetId: result.target.id, targetUrl: result.target.url, environment: result.target.environment || '',
          kind: 'asset', logicalId: asset.documentId, association: asset.documentId, currentUrl: asset.url,
          status: asset.state, source: 'live asset SHA256 observation', observedAt: observed.observedAt, details: asset.reason
        }));
        const mappedBindings = result.target.bindings.concat(result.target.pendingBindings || []);
        (observed.resources || []).filter(resource => mappedBindings.some(binding =>
          binding.listId.toLowerCase() === resource.id.toLowerCase())).forEach(resource => {
          add('Observed resource', { targetId: result.target.id, targetUrl: result.target.url, environment: result.target.environment || '',
            physicalId: resource.id, currentName: resource.title, currentUrl: resource.url, kind: resource.kind,
            association: mappedBindings.filter(value => value.listId.toLowerCase() === resource.id.toLowerCase())
              .map(value => value.resourceId).filter((value, index, values) => values.indexOf(value) === index).join(', '),
            status: result.evidenceState, source: 'live observation', observedAt: observed.observedAt,
            details: 'Rows: ' + resource.itemCount + '; versioning: ' + resource.versioning });
          resource.fields.forEach(field => add('Observed field', { targetId: result.target.id, targetUrl: result.target.url,
            association: resource.id, physicalId: field.id, currentName: field.title, source: 'live observation',
            observedAt: observed.observedAt, status: result.evidenceState, details: 'Internal name: ' + field.internalName +
              '; type: ' + field.type + '; lookup list: ' + field.lookupList + '; lookup field: ' + field.lookupField +
              '; known references: ' + (field.references || []).join('; ') }));
          resource.views.forEach(view => add('Observed view', { targetId: result.target.id, targetUrl: result.target.url,
            association: resource.id, physicalId: view.id, currentName: view.title, source: 'live observation',
            observedAt: observed.observedAt, status: result.evidenceState, details: 'Fields: ' + view.fields.join(', ') +
              '; CAML: ' + view.query + '; known references: ' + (view.references || []).join('; ') }));
        });
        (observed.pages || []).forEach(page => add('Observed page', { targetId: result.target.id, targetUrl: result.target.url,
          logicalId: page.id, kind: 'page', currentName: page.title, currentUrl: page.serverRelativeUrl, source: 'live observation',
          observedAt: observed.observedAt, status: result.evidenceState, details: page.componentIds ?
            'Observed control IDs: ' + page.componentIds.join(', ') : 'Control inventory was not inspected (not verified).' }));
      }
      result.findings.forEach(finding => {
        add('Analysis punch list', {
        targetId: finding.targetId, targetUrl: finding.targetUrl, environment: result.target.environment || '',
        kind: finding.kind, logicalId: finding.objectId, currentName: finding.name, currentUrl: finding.currentUrl,
        status: finding.outcome, source: includeLive ? 'analysis / ' + result.evidenceState : 'Live Verification Not Included', observedAt: finding.observedAt,
        details: 'Finding: ' + finding.id + '; rule: ' + finding.ruleId + '; severity: ' + finding.severity +
          '; observed: ' + finding.observed + '; expected: ' + finding.expected + '; manual action: ' + finding.action +
          '; references: ' + finding.references.join('; ') + '; blockers: ' + finding.blockers.join('; ')
        });
        if (finding.outcome !== 'conforming') {
          report.rows[report.rows.length - 1].alert = finding.severity === 'blocker' ? 'blocker' : 'warning';
        }
      });
    });
    if (!analysis.targets.length) { report.complete = false; }
    add('Issues', { status: sourceSolution.issues.state, details: sourceSolution.issues.state === 'available' ?
      'Open: ' + sourceSolution.issues.open + '; closed: ' + sourceSolution.issues.closed + '; bugs: ' + sourceSolution.issues.bugs +
        '; enhancements: ' + sourceSolution.issues.enhancements : sourceSolution.issues.error || 'Issue counts were not requested.' });
    add('Deployment summary', { status: sourceSolution.deploymentState.state,
      details: sourceSolution.deploymentState.error || 'Outcomes below are separated by operation kind; no deployment inferred from validation.' });
    sourceSolution.deployments.forEach(deployment => add('Deployment outcome', { targetId: deployment.targetId,
      targetUrl: deployment.targetUrl || '', environment: deployment.environment || '',
      kind: deployment.operationKind, logicalId: deployment.runId, status: deployment.outcome, observedAt: deployment.completedAt,
      details: 'Release: ' + deployment.releaseId + '; operation kind: ' + deployment.operationKind }));
    if (sourceSolution.issues.state === 'failed' || sourceSolution.deploymentState.state === 'failed' || sourceSolution.errors.length) { report.complete = false; }
    sourceSolution.errors.forEach(value => report.errors.push(solution.id + ': ' + value));
    sourceSolution.exclusions.forEach(value => report.exclusions.push(solution.id + ': ' + value));
    report.comparisons.push(...compareExpectedItems(sourceSolution, analysis, report.rows, includeLive));
    analysis.targets.forEach(target => target.findings.filter(finding => finding.outcome !== 'conforming').forEach(finding => {
      report.rows.filter(row => row.solutionId === solution.id &&
        row.section !== 'Analysis punch list' &&
        (!row.targetId || row.targetId === finding.targetId) &&
        (row.logicalId === finding.objectId || row.association === finding.objectId)).forEach(row => {
          if (row.alert !== 'blocker') { row.alert = finding.severity === 'blocker' ? 'blocker' : 'warning'; }
          const label = row.alert === 'blocker' ? 'Alert: Nonconforming' : 'Warning: Not Verified Or Version Difference';
          if (row.status.indexOf(label) < 0) { row.status = label + '; ' + row.status; }
        });
    }));
  });
  report.comparisons.forEach(item => report.rows.push({
    section: 'Expected item comparison', solutionId: item.solutionId, solutionName: item.solutionName,
    targetId: item.targetId, targetUrl: item.destination, environment: '', association: item.parent,
    kind: item.kind, logicalId: item.logicalId, physicalId: '', originalName: item.name, originalUrl: '',
    currentName: item.currentName, currentUrl: item.currentUrl, management: '', status: item.status,
    source: 'scoped expected-item comparison', observedAt: item.observedAt, details: item.reason + '; ' + item.details
  }));
  report.errors.forEach(error => report.rows.push({
    section: 'Report failure', solutionId: '', solutionName: '', targetId: '', targetUrl: '', environment: '', association: '',
    kind: '', logicalId: '', physicalId: '', originalName: '', originalUrl: '', currentName: '', currentUrl: '',
    management: '', status: 'incomplete / not verified', source: 'registry reader', observedAt: '', details: error
  }));
  report.exclusions.forEach(exclusion => report.rows.push({
    section: 'Exclusion', solutionId: '', solutionName: '', targetId: '', targetUrl: '', environment: '', association: '',
    kind: '', logicalId: '', physicalId: '', originalName: '', originalUrl: '', currentName: '', currentUrl: '',
    management: '', status: 'manual review', source: 'report scope', observedAt: '', details: exclusion
  }));
  return report;
}

/** Presence is separate from management/compliance. Only scoped current reads can establish absence. */
function compareExpectedItems(source: SolutionInventorySource, analysis: SolutionAnalysis, rows: InventoryRow[],
  includeLive: boolean): InventoryComparison[] {
  const solution = source.definition;
  const expectedSections = ['Resource', 'Field', 'View', 'Dataset', 'Page', 'Control', 'Known reference', 'Document',
    'Solution Asset', 'Prerequisite', 'Portable security group', 'Portable security profile', 'Security association', 'Power Platform'];
  const expected = rows.filter(row => row.solutionId === solution.id && expectedSections.indexOf(row.section) >= 0);
  const targets = source.targets.filter(target => target.active);
  const results: InventoryComparison[] = [];
  (targets.length ? targets : [undefined]).forEach(target => {
    const result = target && analysis.targets.filter(value => value.target.id === target.id)[0];
    const matches = target ? source.evidence.filter(value => value.solutionId === solution.id && value.targetId === target.id) : [];
    const observed = includeLive && result && result.evidenceState === 'current' && matches.length === 1 ? matches[0] : undefined;
    let plan: Plan;
    let planError = '';
    if (observed) {
      try { plan = makePlan(solution, target.url, observed.resources || [], target.bindings, false); } catch (error) {
        planError = error.message || String(error);
      }
    }
    expected.forEach(item => {
      const parentResource = solution.resources.filter(value => value.id === item.association)[0];
      const parentPage = solution.pages.filter(value => value.id === item.association.split('/')[0])[0];
      const row: InventoryComparison = {
        solutionId: solution.id, solutionName: solution.name, targetId: target ? target.id : '',
        destination: target ? target.url : '', name: item.originalName || item.originalUrl || item.logicalId || item.details,
        parent: parentResource ? resourceTitle(solution, parentResource) : parentPage ? parentPage.title : solution.name,
        kind: item.section === 'Resource' ? item.kind : item.section,
        status: 'Not Checked', reason: !includeLive ? 'Live destination checks were not requested.' :
          !target ? 'No selected active destination is available.' : 'No supported destination check is available for this saved item.',
        currentName: '', currentUrl: '', logicalId: item.logicalId, observedAt: observed ? observed.observedAt : '', details: item.details
      };
      const resourceId = item.section === 'Resource' ? item.logicalId : parentResource ? parentResource.id : '';
      const resource = solution.resources.filter(value => value.id === resourceId)[0];
      const supported = !!resource && ['Resource', 'Field', 'View'].indexOf(item.section) >= 0 ||
        item.section === 'Page' || item.section === 'Solution Asset';
      if (includeLive && target && supported) {
        row.status = 'Unable To Verify';
        row.reason = !observed ? 'Current, unique evidence matching this definition and destination is unavailable; analyze again.' :
          'The required scoped destination read or identity mapping is incomplete.';
        if (observed && resource) {
          const pending = (target.pendingBindings || []).filter(value => value.resourceId === resourceId);
          const bindings = pending.length ? pending : target.bindings.filter(value => value.resourceId === resourceId);
          const binding = bindings.length === 1 ? bindings[0] : undefined;
          const actuals = binding ? (observed.resources || []).filter(value =>
            value.id.toLowerCase() === binding.listId.toLowerCase()) : [];
          const actual = actuals.length === 1 ? actuals[0] : undefined;
          const inspected = !!observed.resourcesComplete || (observed.inspectedResourceIds || []).indexOf(resourceId) >= 0;
          if (binding && inspected && actuals.length <= 1) {
            let present = !!actual;
            let ambiguous = false;
            if (item.section === 'Field' || item.section === 'View') {
              const mapped = binding[item.section === 'Field' ? 'fields' : 'views'][item.logicalId];
              const field = resource.fields.filter(value => value.id === item.logicalId)[0];
              const children = actual ? item.section === 'Field' ? actual.fields.filter(value => mapped ?
                value.id.toLowerCase() === mapped.id.toLowerCase() : value.internalName.toLowerCase() === field.internalName.toLowerCase()) :
                actual.views.filter(value => mapped ? value.id.toLowerCase() === mapped.id.toLowerCase() :
                  value.title.toLowerCase() === item.originalName.toLowerCase()) : [];
              ambiguous = children.length > 1;
              present = children.length === 1;
              row.currentName = present ? children[0].title : '';
            } else { row.currentName = actual ? actual.title : ''; }
            row.currentUrl = actual ? actual.url : binding.url;
            if (!ambiguous) {
              row.status = present ? 'Found' : observed.errors.length ? 'Unable To Verify' : 'Missing';
              row.reason = present ? 'Found in the scoped destination read. Presence is not compliance or runtime verification.' :
                observed.errors.length ? 'Read failures prevent confirming absence: ' + observed.errors.join('; ') :
                  'Not present in the successfully inspected bound destination scope.';
              if (present) {
                const issues = plan ? plan.issues.filter(value => value.resourceId === resourceId &&
                  (item.section === 'Resource' ? value.kind === 'resource' : value.objectId === item.logicalId)) : [];
                const changes = plan ? plan.operations.filter(value => value.resourceId === resourceId &&
                  (item.section === 'Resource' ? value.action === 'updateResource' :
                    value.objectId === item.logicalId && (value.action === 'updateField' || value.action === 'updateView'))) : [];
                const naming = result.findings.filter(value => value.ruleId === 'naming.resource' && value.objectId === resourceId);
                const unknown = issues.some(value => value.code === 'metadata');
                const differences = issues.filter(value => value.code !== 'metadata' && value.code !== 'registration');
                if (unknown || !plan) {
                  row.status = 'Unable To Verify'; row.reason = planError || issues.map(value => value.message).join(' ');
                } else if (changes.length || differences.length || item.section === 'Resource' && naming.some(value => value.outcome === 'nonconforming')) {
                  row.status = 'Different';
                  row.reason = differences.map(value => value.message).concat(changes.map(value => value.label),
                    item.section === 'Resource' ? naming.filter(value => value.outcome === 'nonconforming')
                      .map(value => value.observed + '; expected: ' + value.expected) : []).join(' ');
                }
                if (issues.some(value => value.code === 'registration')) { row.reason += ' Logical registration is not verified.'; }
              }
            }
          }
        } else if (observed && item.section === 'Page') {
          const pages = (observed.pages || []).filter(value => value.id === item.logicalId);
          if ((observed.pagesComplete || (observed.inspectedPageIds || []).indexOf(item.logicalId) >= 0) && pages.length <= 1) {
            row.status = pages.length ? 'Found' : observed.errors.length ? 'Unable To Verify' : 'Missing';
            row.reason = pages.length ? 'Page found. Contents, controls, dependencies and permissions are separate checks.' :
              observed.errors.length ? 'Read failures prevent confirming page absence: ' + observed.errors.join('; ') :
                'Page not present in the successfully inspected destination page scope.';
            if (pages.length) {
              row.currentName = pages[0].title; row.currentUrl = pages[0].serverRelativeUrl;
              const different = result.findings.filter(value => value.kind === 'page' && value.objectId === item.logicalId &&
                value.outcome === 'nonconforming' && (value.ruleId === 'pages.folder-name' || value.ruleId.indexOf('portability.') === 0));
              if (different.length) { row.status = 'Different'; row.reason = different.map(value => value.observed).join(' '); }
            }
          }
        } else if (observed && item.section === 'Solution Asset') {
          const assets = (observed.assetObservations || []).filter(value => value.documentId === item.logicalId);
          if (assets.length === 1) {
            row.status = assets[0].state === 'verified' ? 'Found' : assets[0].state === 'conflict' ? 'Different' : 'Unable To Verify';
            row.reason = assets[0].reason; row.currentUrl = assets[0].url;
            const differences = result.findings.filter(value => value.objectId === item.logicalId &&
              value.ruleId.indexOf('assets.') === 0 && value.outcome === 'nonconforming');
            if (differences.length) { row.status = 'Different'; row.reason += ' ' + differences.map(value => value.observed).join(' '); }
          }
        }
      }
      if (item.section === 'Power Platform') {
        row.reason = 'Saved package metadata only; Power Platform destination import, connections and runtime were not checked.';
      }
      if (observed && observed.errors.length) { row.details += '; Read failures: ' + observed.errors.join('; '); }
      results.push(row);
    });
  });
  return results;
}
/** Do not serialize arbitrary source objects, page canvases, document bytes or issue bodies. */
export function inventoryCsv(report: InventoryReport): string {
  const cell = (value: string): string => {
    const redacted = String(value).replace(/(https?:\/\/)[^/\s@]+@/gi, '$1[redacted]@')
      .replace(/([?&](?:access_token|token|password|secret|client_secret|sig)=)[^&\s]*/gi, '$1[redacted]');
    const safe = /^[\s\u0000-\u001f]*[=+\-@]/.test(redacted) ? '\'' + redacted : redacted;
    return '"' + safe.replace(/"/g, '""') + '"';
  };
  return '\ufeff' + [inventoryColumns.map(cell).join(',')].concat(report.rows.map(row =>
    inventoryColumns.map(column => cell(row[column])).join(','))).join('\r\n');
}

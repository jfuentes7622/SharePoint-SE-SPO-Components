import { DeploymentEnvironment, LiveResource, SolutionDocument } from './engine';
import { SharePointStore, StoredSolution, PageBrowser, ReleaseSummary, RunSummary, RunReport } from './SharePointStore';
import { IssueCatalog, IssueRecord, closedIssue } from './issueModel';
import { captureBindings } from './resourceCapture';
import { pageTarget } from './pagePortability';
import { AnalysisTarget, TargetAnalysisEvidence, solutionAnalysisKey } from './solutionAnalysis';
import { RegistryInventorySource, SolutionInventorySource, InventoryIssueSummary } from './solutionInventory';
import { CurrentWebInventoryInspection } from './solutionInventoryInspection';
import { TargetContext } from './deploymentTargets';

export interface InventoryTargetSelection { solutionId: string; targetId: string; }
export interface InventoryTargetOption extends InventoryTargetSelection { label: string; url: string; environment: string; }

export interface IInventoryIssueReader {
  ready: boolean;
  catalogs: () => Promise<IssueCatalog[]>;
  issues: (catalog: IssueCatalog) => Promise<IssueRecord[]>;
}
/** Public read surface of an already-connected, current single-web SharePointStore. */
export interface ICurrentWebInventoryStore {
  readonly webUrl: string;
  readonly storageWebUrl?: string;
  readonly environment?: DeploymentEnvironment;
  readonly environmentReady?: boolean;
  readonly issues?: IInventoryIssueReader;
  listSolutions: () => Promise<{ Id: number; Title: string; SolutionId: string }[]>;
  load: (rowId: number) => Promise<StoredSolution>;
  inventory: SharePointStore['inventory'];
  browsePages: (folderUrl?: string) => Promise<PageBrowser>;
  publishedReleases: (stored: StoredSolution) => Promise<ReleaseSummary[]>;
  runs: (solutionId: string) => Promise<RunSummary[]>;
  readRun: (runId: string) => Promise<RunReport>;
  documentUrl?: (document: SolutionDocument) => string;
  inspectCurrentWebSolution?: (stored: StoredSolution, inventory: LiveResource[]) => Promise<CurrentWebInventoryInspection>;
  deploymentTargets?: (solutionId: string) => Promise<TargetContext[]>;
  forInventoryTarget?: (context: TargetContext) => Promise<ICurrentWebInventoryStore>;
}
function errorText(error: Error): string { return error.message || String(error); }
function sameWeb(left: string, right: string): boolean {
  return left.replace(/\/$/, '').toLowerCase() === right.replace(/\/$/, '').toLowerCase();
}
function copy<T>(value: T): T { return JSON.parse(JSON.stringify(value)); }

/**
 * No connect/setup, Compare, capturePage, claim mutation or provisioning calls.
 * Paths use the existing pageTarget resolver, then actual folder enumeration.
 */
export class SolutionInventoryReader {
  public constructor(private store: ICurrentWebInventoryStore, private progress?: (stage: string, current?: string) => void) { }

  /** Registry metadata only: never opens a destination or initializes storage. */
  public discover = async (scope: 'selected' | 'all', selectedSolutionId: string): Promise<InventoryTargetOption[]> => {
    const rows = await this.store.listSolutions();
    const options: InventoryTargetOption[] = [];
    for (const row of rows.filter(value => scope === 'all' || value.SolutionId === selectedSolutionId)) {
      const targets = this.store.deploymentTargets ? await this.store.deploymentTargets(row.SolutionId) : [];
      targets.forEach(target => options.push({ solutionId: row.SolutionId, targetId: target.id, label: row.Title + ' / ' + target.label,
        url: target.destination.url, environment: target.environment }));
      if (!targets.length) { options.push({ solutionId: row.SolutionId, targetId: 'current-web', label: row.Title + ' / Current Web (Legacy)',
        url: this.store.webUrl, environment: this.store.environmentReady ? this.store.environment : '' }); }
    }
    return options;
  }

  /** Bound callback: pass reader.load directly to InventoryPanel.load. */
  public load = async (scope: 'selected' | 'all', selectedSolutionId: string, includeLive: boolean,
    selections?: InventoryTargetSelection[]): Promise<RegistryInventorySource> => {
    if (scope !== 'selected' && scope !== 'all' || scope === 'selected' && !selectedSolutionId) {
      throw new Error('Select one solution or explicitly request all solutions in the current registry.');
    }
    const observationStarted = new Date().toISOString();
    if (this.progress) { this.progress('Registry'); }
    const listed = await this.store.listSolutions();
    if (!Array.isArray(listed) || listed.some(row => !row || typeof row.SolutionId !== 'string' || !row.SolutionId ||
        typeof row.Title !== 'string' || typeof row.Id !== 'number' || row.Id <= 0 || row.Id % 1 !== 0)) {
      throw new Error('The registry returned an invalid solution identity. No complete inventory is available.');
    }
    const result: RegistryInventorySource = { registryUrl: this.store.storageWebUrl || this.store.webUrl, complete: true, solutions: [], failures: [] };
    const rows = listed.filter(row => scope === 'all' || row.SolutionId === selectedSolutionId);
    if (scope === 'selected' && !rows.length) {
      result.complete = false;
      result.failures.push({ solutionId: selectedSolutionId, name: '', error: 'Selected solution is missing or inaccessible in the current registry.' });
      return result;
    }
    const loaded: { stored: StoredSolution; source: SolutionInventorySource; contexts: TargetContext[] }[] = [];
    for (const row of rows) {
      if (listed.filter(value => value.SolutionId === row.SolutionId || value.Id === row.Id).length !== 1) {
        result.complete = false;
        if (!result.failures.some(value => value.solutionId === row.SolutionId)) {
          result.failures.push({ solutionId: row.SolutionId, name: row.Title, error: 'Duplicate registry identity; do not infer registration or ownership.' });
        }
        continue;
      }
      try {
        if (this.progress) { this.progress('Definition', row.Title); }
        const stored = await this.store.load(row.Id);
        if (!stored || stored.rowId !== row.Id || stored.definition.id !== row.SolutionId) {
          throw new Error('Loaded definition does not match the requested registry identity.');
        }
        const contexts = this.store.deploymentTargets ? await this.store.deploymentTargets(stored.definition.id) : [];
        const requested = (targetId: string): boolean => selections === undefined ? !contexts.length :
          selections.some(value => value.solutionId === row.SolutionId && value.targetId === targetId);
        const target: AnalysisTarget = {
          id: 'current-web', url: this.store.webUrl, active: requested('current-web'),
          environment: this.store.environmentReady ? this.store.environment : undefined,
          siteId: '', webId: '', mappingRevision: stored.etag || '',
          bindings: copy(stored.bindings), pendingBindings: [], pages: [], groupMappings: {}
        };
        const source: SolutionInventorySource = {
          definition: copy(stored.definition), draftReference: stored.draftVersion || stored.draftEtag || '',
          publishedReferences: stored.currentRelease ? [stored.currentRelease] : [], documentUrls: {},
          targets: contexts.length ? contexts.map(context => ({
            id: context.id, url: context.destination.url, environment: context.environment, active: requested(context.id),
            siteId: context.destination.siteId, webId: context.destination.webId, mappingRevision: '',
            bindings: [], pendingBindings: [], pages: [], groupMappings: {}
          })) : [target], evidence: [], issues: { state: 'not requested', error: 'Issue counts were not requested.' },
          deploymentState: { state: 'not requested' }, deployments: [], errors: [], exclusions: [
            'Only explicitly selected registered destinations are read; this is not tenant discovery.',
            'Native identities, ownership and ACLs require explicit current-web inspection; missing or failed inspection remains not verified.',
            'Saved page paths are resolved through the existing pageTarget helper; no pages are moved or captured.',
            'Only explicit live page snapshots and component/asset observations are inspected; absent or unsupported evidence is Not Verified.',
            'Observations are authorized point-in-time reads, not an atomic snapshot or continuous monitoring.'
          ]
        };
        (selections || []).filter(value => value.solutionId === row.SolutionId).forEach(selection => {
          if (!source.targets.some(value => value.id === selection.targetId)) {
            result.complete = false;
            source.errors.push('Selected target is no longer registered: ' + selection.targetId + '. No fallback destination was read.');
          }
        });
        (source.definition.documents || []).forEach(document => {
          if (this.store.documentUrl) {
            try { source.documentUrls[document.id] = this.store.documentUrl(document); } catch (error) {
              source.errors.push('Document URL ' + document.id + ': ' + errorText(error));
            }
          } else { source.exclusions.push('Associated document URL is not available from this reader: ' + document.id); }
        });
        stored.definition.pages.forEach(page => {
          try { target.pages.push({ pageId: page.id, nativeId: '', url: pageTarget(page, this.store.webUrl), securityPath: '' }); } catch (error) {
            source.errors.push('Cannot resolve registered page ' + page.id + ': ' + errorText(error));
          }
        });
        if (!this.store.environmentReady) { source.exclusions.push('The current web environment designation has not been verified.'); }
        result.solutions.push(source); loaded.push({ stored, source, contexts });
      } catch (error) {
        result.complete = false;
        result.failures.push({ solutionId: row.SolutionId, name: row.Title, error: errorText(error) });
      }
    }
    const folders: { [url: string]: PageBrowser } = {};
    const folderErrors: { [url: string]: string } = {};
    for (const entry of loaded) {
      const source = entry.source;
      const stored = entry.stored;
      if (this.progress) { this.progress('Evidence', stored.definition.name); }
      try {
        source.publishedReferences = (await this.store.publishedReleases(stored)).map(release => release.id);
        if (stored.currentRelease && source.publishedReferences.indexOf(stored.currentRelease) < 0) {
          source.errors.push('The saved current release was not returned by the published release reader: ' + stored.currentRelease);
          source.publishedReferences.push(stored.currentRelease);
        }
      } catch (error) { source.errors.push('Published release inventory failed: ' + errorText(error)); }
      await this.readDeployments(stored, source);
      if (includeLive) {
        source.issues = await this.readIssueCounts(stored.definition.id);
        if (!entry.contexts.length && source.targets[0].active) {
          let live: LiveResource[]; let inventoryError = '';
          try {
            if (this.progress) { this.progress('Live', stored.definition.name); }
            live = await this.store.inventory(undefined, { solution: stored.definition, bindings: stored.bindings,
              captures: stored.captures || [], cleanup: false });
            if (!Array.isArray(live)) { throw new Error('No valid live resource inventory was returned.'); }
          } catch (error) { live = undefined; inventoryError = 'Cannot inspect current-web resources: ' + errorText(error); }
          await this.readEvidence(stored, source, live, inventoryError, observationStarted, folders, folderErrors);
        }
        for (const context of entry.contexts.filter(value => source.targets.some(target => target.id === value.id && target.active))) {
          const target = source.targets.filter(value => value.id === context.id)[0];
          try {
            if (!this.store.forInventoryTarget) { throw new Error('Read-only registered-target adapter is not available.'); }
            const destination = await this.store.forInventoryTarget(context);
            if (!sameWeb(destination.webUrl, context.destination.url)) { throw new Error('Destination reader identity does not match the selected target.'); }
            const targetStored = await destination.load(stored.rowId);
            if (targetStored.definition.id !== stored.definition.id || !targetStored.targetContext ||
                targetStored.targetContext.id !== context.id) { throw new Error('Destination mapping does not match the selected solution and target.'); }
            if (JSON.stringify(targetStored.definition) !== JSON.stringify(source.definition)) {
              throw new Error('Destination execution draft differs from the central saved definition; source requirements were not substituted.');
            }
            target.bindings = copy(targetStored.bindings); target.groupMappings = copy(targetStored.groupMappings || {});
            target.mappingRevision = targetStored.targetEtag || targetStored.etag || '';
            stored.definition.pages.forEach(page => target.pages.push({ pageId: page.id, nativeId: '',
              url: pageTarget(page, context.destination.url), securityPath: '' }));
            const targetLive = await destination.inventory(undefined, { solution: targetStored.definition, bindings: targetStored.bindings,
              captures: targetStored.captures || [], cleanup: false });
            if (!Array.isArray(targetLive)) { throw new Error('No valid destination inventory was returned.'); }
            const reader = new SolutionInventoryReader(destination, this.progress);
            await reader.readEvidence(targetStored, source, targetLive, '', observationStarted, {}, {}, target);
          } catch (error) {
            result.complete = false;
            source.errors.push('Target ' + context.id + ' (' + context.destination.url + '): ' + errorText(error));
          }
        }
      }
    }
    if (this.progress) { this.progress('Complete'); }
    return result;
  }

  private async readIssueCounts(solutionId: string): Promise<InventoryIssueSummary> {
    if (!this.store.issues || !this.store.issues.ready) {
      return { state: 'not requested', error: 'Tracker is not connected; this read-only inventory does not initialize or reconnect it.' };
    }
    try {
      const catalogs = (await this.store.issues.catalogs()).filter(value => value.solutionId === solutionId);
      if (catalogs.length !== 1) { throw new Error('One accessible tracker catalog is required; absence is not a verified zero issue count.'); }
      const issues = await this.store.issues.issues(catalogs[0]);
      const open = issues.filter(issue => !closedIssue(issue.status));
      return { state: 'available', open: open.length, closed: issues.length - open.length,
        bugs: open.filter(issue => issue.type === 'Bug').length, enhancements: open.filter(issue => issue.type === 'Enhancement').length };
    } catch (error) { return { state: 'failed', error: errorText(error) }; }
  }

  private async readDeployments(stored: StoredSolution, source: SolutionInventorySource): Promise<void> {
    source.deploymentState = { state: 'available' };
    try {
      const summaries = await this.store.runs(stored.definition.id);
      for (const summary of summaries) {
        try {
          const run = await this.store.readRun(summary.Title);
          if (run.solutionId !== stored.definition.id || run.id !== summary.Title) { throw new Error('Recorded run identity does not match this solution.'); }
          source.deployments.push({
            operationKind: run.operationKind || 'not recorded', targetId: (source.targets.filter(target => sameWeb(run.target, target.url))[0] || { id: '' }).id,
            targetUrl: run.target, environment: run.environment || '', outcome: run.status, completedAt: run.finished || '',
            releaseId: run.releaseId, runId: run.id
          });
        } catch (error) {
          source.deploymentState = { state: 'failed', error: 'One or more run reports could not be inspected.' };
          source.errors.push('Run ' + summary.Title + ': ' + errorText(error));
        }
      }
    } catch (error) { source.deploymentState = { state: 'failed', error: errorText(error) }; }
  }

  private async readEvidence(stored: StoredSolution, source: SolutionInventorySource, live: LiveResource[], inventoryError: string, observedAt: string,
    folders: { [url: string]: PageBrowser }, folderErrors: { [url: string]: string }, selectedTarget?: AnalysisTarget): Promise<void> {
    const target = selectedTarget || source.targets[0];
    const observed: TargetAnalysisEvidence = {
      solutionId: stored.definition.id, targetId: target.id, key: '', observedAt,
      resources: [], resourcesComplete: false, inspectedResourceIds: [],
      pages: [], pagesComplete: false, inspectedPageIds: [],
      claimsComplete: false, errors: [], exclusions: [
        'Folder browsing alone does not verify native identities, ownership or ACLs; those require explicit current-web inspection.',
        'Only registered page paths are inspected; unsupported control code and external dependencies remain outside certified coverage.',
        'A resource or page absent from the readable collection may be missing or inaccessible; absence is not certified.'
      ]
    };
    if (inventoryError) { observed.errors.push(inventoryError); }
    if (live) {
      try {
        const resolved = captureBindings(stored.bindings, stored.captures || [], live, this.store.webUrl);
        target.pendingBindings = resolved.filter(binding => (stored.captures || []).some(capture => capture.resourceId === binding.resourceId));
      } catch (error) { observed.errors.push('Pending capture mappings are not verified: ' + errorText(error)); }
      const bindings = target.bindings.concat(target.pendingBindings || []);
      observed.resources = copy(live.filter(resource => bindings.some(binding => binding.listId.toLowerCase() === resource.id.toLowerCase())));
      source.definition.resources.forEach(resource => {
        const pending = (target.pendingBindings || []).filter(binding => binding.resourceId === resource.id);
        const matches = pending.length ? pending : target.bindings.filter(binding => binding.resourceId === resource.id);
        if (matches.length === 1 && observed.resources.some(value => value.id.toLowerCase() === matches[0].listId.toLowerCase())) {
          observed.inspectedResourceIds.push(resource.id);
        } else { observed.errors.push('Resource ' + resource.id + ' was not resolved to one readable bound native list/library.'); }
      });
    }
    // Registered destinations may have explicit page-path overrides. Their native inspection
    // resolves those paths; do not first read a synthetic source-derived folder.
    for (const mapping of selectedTarget && this.store.inspectCurrentWebSolution ? [] : target.pages) {
      const folder = mapping.url.slice(0, mapping.url.lastIndexOf('/'));
      const key = folder.toLowerCase();
      if (!folders[key] && !folderErrors[key]) {
        try { folders[key] = await this.store.browsePages(folder); } catch (error) { folderErrors[key] = errorText(error); }
      }
      if (folderErrors[key]) {
        observed.errors.push('Page ' + mapping.pageId + ': ' + folderErrors[key]); continue;
      }
      const found = folders[key].entries.filter(page => !page.isFolder && sameWeb(page.serverRelativeUrl, mapping.url));
      if (found.length !== 1) {
        observed.errors.push('Page ' + mapping.pageId + ' was not returned as one readable page; missing and inaccessible are not distinguished.'); continue;
      }
      observed.pages.push({ id: mapping.pageId, title: found[0].title, serverRelativeUrl: found[0].serverRelativeUrl });
      observed.inspectedPageIds.push(mapping.pageId);
    }
    if (this.store.inspectCurrentWebSolution && live) {
      try {
        const inspection = await this.store.inspectCurrentWebSolution(stored, live);
        if (!inspection || inspection.solutionId !== stored.definition.id || !sameWeb(inspection.targetUrl, this.store.webUrl) ||
            inspection.registryEtag !== stored.etag || inspection.draftEtag !== stored.draftEtag ||
            inspection.captureEtag !== (stored.captureEtag || '')) {
          observed.nativeStateChanged = true;
          observed.errors.push('Explicit inspection does not match the saved solution, current web or mapping/draft revisions.');
        } else {
          target.siteId = inspection.siteId; target.webId = inspection.webId;
          target.groupMappings = copy(inspection.groupMappings);
          inspection.pages.forEach(page => {
            const existing = target.pages.filter(value => value.pageId === page.pageId);
            if (existing.length === 1) { target.pages[target.pages.indexOf(existing[0])] = copy(page); }
          });
          inspection.pageObservations.forEach(page => {
            observed.pages = observed.pages.filter(value => value.id !== page.id).concat([copy(page)]);
            if (observed.inspectedPageIds.indexOf(page.id) < 0) { observed.inspectedPageIds.push(page.id); }
          });
          observed.claims = copy(inspection.claims); observed.claimsComplete = inspection.claimsComplete;
          observed.security = inspection.security ? copy(inspection.security) : undefined;
          observed.dependencies = copy(inspection.dependencies);
          observed.livePages = inspection.livePages ? copy(inspection.livePages) : undefined;
          observed.controlCatalog = inspection.controlCatalog ? copy(inspection.controlCatalog) : undefined;
          observed.assetReferences = inspection.assetReferences ? copy(inspection.assetReferences) : undefined;
          observed.assetFolder = inspection.assetFolder ? copy(inspection.assetFolder) : undefined;
          observed.assetObservations = inspection.assetObservations ? copy(inspection.assetObservations) : undefined;
          observed.nativeStateChanged = inspection.nativeStateChanged;
          observed.errors = observed.errors.concat(inspection.errors);
          observed.exclusions = observed.exclusions.concat(inspection.exclusions);
        }
      } catch (error) { observed.errors.push('Explicit current-web inspection failed: ' + errorText(error)); }
    } else {
      observed.exclusions.push('No explicit current-web inspection was available; native identities, claims, ACLs and dependencies remain not verified.');
    }
    observed.key = solutionAnalysisKey(source.definition, target);
    source.evidence.push(observed);
  }
}

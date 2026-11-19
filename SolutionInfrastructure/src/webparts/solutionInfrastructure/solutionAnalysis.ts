import { SolutionDefinition, ResourceDefinition, Binding, LiveResource, DeploymentEnvironment, PageRegistration, resourceTitle, suggestedResourceUrl, solutionAssets } from './engine';
import { scopeSecurityProfile, securityGroupName } from './solutionSecurity';
import { SolutionSecurityReview, validateSolutionSecurityRole, validatePrivateFolderLimitedAccessRole, securityAssignmentsEqual, SecurityAssignment } from './SolutionSecurityStore';
import { pageInventory, pageMarkup, solutionAssetFolder, pageAssetTarget } from './pagePortability';
import { ManagementStatus, classifySolutionManagement } from './solutionManagement';
import { pagePortabilityFindings } from './solutionPortability';
import { evaluatePageControlVersions } from './pageControlVersions';
import { AssetReferences, AssetFolderObservation, assetReferenceWarnings } from './solutionAssets';

export type VerificationOutcome = 'conforming' | 'nonconforming' | 'not verified';
export type AnalysisAssetKind = 'solution' | 'resource' | 'page';
export interface AnalysisTarget {
  id: string; url: string; environment?: DeploymentEnvironment; active: boolean;
  siteId: string; webId: string; mappingRevision: string;
  bindings: Binding[];
  pendingBindings?: Binding[];
  pages: { pageId: string; nativeId: string; url: string; securityPath: string }[];
  groupMappings: { [logicalId: string]: number };
}
export interface AnalysisClaim {
  kind: 'resource' | 'page'; objectId: string; nativeId: string; url: string;
  registered: boolean; ownerSolutionId: string;
}
export interface DependencyObservation {
  kind: AnalysisAssetKind; objectId: string; outcome: VerificationOutcome;
  observed: string; expected: string; action: string; references: string[]; unsupported: string[];
}
export interface AnalysisSecurityEvidence {
  review: SolutionSecurityReview;
  // The reader must classify actual ACL principals, not infer type from an ID or title.
  principalKinds: { [nativeId: string]: 'group' | 'user' | 'administrator' };
  retainedAdministratorIds: number[];
  descendantsComplete: boolean;
}
export interface AnalysisPageObservation {
  id: string; title: string; serverRelativeUrl: string;
  componentIds?: string[];
}
export interface TargetAnalysisEvidence {
  solutionId: string; targetId: string; key: string; observedAt: string;
  nativeStateChanged?: boolean;
  resources?: LiveResource[]; resourcesComplete?: boolean; inspectedResourceIds?: string[];
  pages?: AnalysisPageObservation[]; pagesComplete?: boolean; inspectedPageIds?: string[];
  claims?: AnalysisClaim[]; claimsComplete?: boolean;
  dependencies?: DependencyObservation[];
  livePages?: PageRegistration[];
  controlCatalog?: { id: string; title: string; version: string }[];
  assetReferences?: AssetReferences[];
  assetFolder?: AssetFolderObservation;
  assetObservations?: { documentId: string; url: string; state: 'verified' | 'not verified' | 'conflict'; reason: string }[];
  security?: AnalysisSecurityEvidence;
  errors: string[]; exclusions: string[];
}
export interface AnalysisFinding {
  id: string; ruleId: string; solutionId: string; targetId: string; targetUrl: string;
  kind: AnalysisAssetKind; objectId: string; name: string; currentUrl: string;
  outcome: VerificationOutcome; severity: 'info' | 'warning' | 'blocker';
  observed: string; expected: string; observedAt: string; action: string;
  references: string[]; blockers: string[];
}
export interface TargetAnalysis {
  target: AnalysisTarget; status: ManagementStatus; outcome: VerificationOutcome;
  evidenceState: 'current' | 'missing' | 'stale'; observedAt: string;
  findings: AnalysisFinding[]; exclusions: string[];
}
export interface SolutionAnalysis {
  solutionId: string; status: ManagementStatus; outcome: VerificationOutcome;
  targets: TargetAnalysis[]; reasons: string[];
}
export interface AnalysisClock { now: string; maxAgeMs: number; }

function canonical(value: Object): string {
  if (Array.isArray(value)) { return '[' + value.map(canonical).join(',') + ']'; }
  if (value && typeof value === 'object') {
    const object = value as { [key: string]: Object };
    return '{' + Object.keys(object).filter(key => object[key] !== undefined).sort()
      .map(key => JSON.stringify(key) + ':' + canonical(object[key])).join(',') + '}';
  }
  return JSON.stringify(value);
}
/** Opaque equality token, not an authorization token. Capture before reading native evidence. */
export function solutionAnalysisKey(solution: SolutionDefinition, target: AnalysisTarget): string {
  return canonical({ solution, target });
}
function samePath(left: string, right: string): boolean {
  try { return decodeURIComponent(left).replace(/\/$/, '').toLowerCase() === decodeURIComponent(right).replace(/\/$/, '').toLowerCase(); } catch (error) { return false; }
}
function webPath(target: AnalysisTarget): string {
  try { return new URL(target.url).pathname.replace(/\/$/, ''); } catch (error) { return ''; }
}
function combine(outcomes: VerificationOutcome[]): VerificationOutcome {
  return outcomes.indexOf('nonconforming') >= 0 ? 'nonconforming' :
    !outcomes.length || outcomes.indexOf('not verified') >= 0 ? 'not verified' : 'conforming';
}
function evidenceCurrent(solution: SolutionDefinition, target: AnalysisTarget, evidence: TargetAnalysisEvidence, clock: AnalysisClock): boolean {
  const age = evidence && Date.parse(clock.now) - Date.parse(evidence.observedAt);
  return !!evidence && evidence.solutionId === solution.id && evidence.targetId === target.id &&
    evidence.key === solutionAnalysisKey(solution, target) && !evidence.nativeStateChanged &&
    isFinite(age) && age >= 0 && isFinite(clock.maxAgeMs) && clock.maxAgeMs > 0 && age <= clock.maxAgeMs;
}
/** No reads or writes: callers supply complete, permission-filtered observations from existing readers. */
export function analyzeSolution(solution: SolutionDefinition, targets: AnalysisTarget[], evidence: TargetAnalysisEvidence[],
  clock: AnalysisClock): SolutionAnalysis {
  const management = classifySolutionManagement(solution);
  const results = targets.filter(target => target.active).map(target => {
    const matches = evidence.filter(value => value.solutionId === solution.id && value.targetId === target.id);
    const observed = matches.length === 1 ? matches[0] : undefined;
    const current = evidenceCurrent(solution, target, observed, clock);
    const findings: AnalysisFinding[] = [];
    const add = (ruleId: string, kind: AnalysisAssetKind, objectId: string, name: string, url: string,
      outcome: VerificationOutcome, actual: string, expected: string, action: string, references: string[] = []): void => {
      findings.push({
        id: [solution.id, target.id, kind, objectId, ruleId].map(encodeURIComponent).join(':'),
        ruleId, solutionId: solution.id, targetId: target.id, targetUrl: target.url, kind, objectId, name, currentUrl: url,
        outcome, severity: outcome === 'conforming' ? 'info' : outcome === 'nonconforming' ? 'blocker' : 'warning',
        observed: actual, expected, observedAt: observed ? observed.observedAt : '', action,
        references: references.slice(), blockers: outcome === 'conforming' ? [] : [actual]
      });
    };
    add('evidence.current', 'solution', solution.id, solution.name, target.url, current ? 'conforming' : 'not verified',
      current ? 'Last verified observation; native edits require reanalysis.' :
        matches.length > 1 ? 'Ambiguous duplicate observations.' : observed ? 'Stale, changed, future-dated or mismatched evidence.' : 'No live observation requested or available.',
      'Current evidence bound to this saved design, target identity and mappings.', 'Run read-only Analyze again.');
    add('target.identity', 'solution', solution.id, solution.name, target.url,
      current && !!target.siteId && !!target.webId && !!target.mappingRevision && !!target.environment ? 'conforming' : 'not verified',
      'Site: ' + target.siteId + '; web: ' + target.webId + '; mappings: ' + target.mappingRevision,
      'Verified destination identity and mapping revision.', 'Verify the configured destination using the existing target reader.');
    if (observed) {
      observed.errors.forEach((error, index) => add('inspection.error.' + index, 'solution', solution.id, solution.name,
        target.url, 'not verified', error, 'Successful authorized read.', 'Resolve the read failure and analyze again.'));
    }
    const dependencies = (kind: AnalysisAssetKind, objectId: string, name: string, url: string): void => {
      const checks = current && observed.dependencies ? observed.dependencies.filter(value => value.kind === kind && value.objectId === objectId) : [];
      const outcome = !checks.length ? 'not verified' : combine(checks.map(value =>
        value.unsupported.length ? combine([value.outcome, 'not verified']) : value.outcome));
      add('dependencies.known', kind, objectId, name, url, outcome,
        checks.length ? checks.map(value => value.observed + (value.unsupported.length ? '; Unsupported: ' + value.unsupported.join('; ') : '')).join('\n') :
          'Supported references, control availability and known dependencies have not been verified.',
        checks.length ? checks.map(value => value.expected).join('\n') : 'Verify supported captured controls, URL/resource/schema references and declared prerequisites.',
        checks.length ? checks.map(value => value.action).join('\n') : 'Run existing dependency readers; manually review unsupported settings.',
        checks.reduce((all, value) => all.concat(value.references), [] as string[]));
    };
    const registration = (kind: 'resource' | 'page', id: string, nativeId: string, name: string, url: string): void => {
      const claims = current && observed.claimsComplete ? (observed.claims || []).filter(value =>
        value.kind === kind && (value.objectId === id || !!nativeId && value.nativeId === nativeId || !!url && samePath(value.url, url))) : [];
      const foreign = claims.some(value => !!value.ownerSolutionId && value.ownerSolutionId !== solution.id);
      const valid = claims.length === 1 && !!nativeId && claims[0].objectId === id && claims[0].nativeId === nativeId &&
        samePath(claims[0].url, url) && claims[0].registered && claims[0].ownerSolutionId === solution.id;
      add('registration.exclusive', kind, id, name, url,
        foreign ? 'nonconforming' : !current || !observed.claimsComplete ? 'not verified' : valid ? 'conforming' : 'nonconforming',
        claims.length ? claims.map(value => 'Registered: ' + value.registered + '; owner: ' + value.ownerSolutionId + '; native: ' + value.nativeId + '; URL: ' + value.url).join('\n') :
          'No verified exclusive registration/ownership.',
        'One current registration and exclusive native claim for this solution and physical asset.',
        foreign ? 'Resolve the ownership conflict manually; do not reassign the asset.' : 'Review registration and native claims; Analyze never registers an asset.');
    };
    const security = (kind: 'resource' | 'page', id: string, name: string, url: string): void => {
      const profile = scopeSecurityProfile(solution, kind, id);
      const securityEvidence = current ? observed.security : undefined;
      const review = securityEvidence ? securityEvidence.review : undefined;
      const resource = kind === 'resource' ? solution.resources.filter(value => value.id === id)[0] : undefined;
      const privateFolders = kind === 'resource' && solution.security ? (solution.security.folders || []).filter(folder => folder.resourceId === id) : [];
      const verifiedPrivateChildren: number[] = [];
      const verifiedPrivatePrincipals: number[] = [];
      const mapped = target.bindings.filter(binding => binding.resourceId === id);
      const nativePath = mapped.length === 1 ? "/web/lists(guid'" + mapped[0].listId + "')" : '';
      if (resource && resource.itemPrivacy) {
        const policies = review && review.itemPrivacy ? review.itemPrivacy.filter(candidate => candidate.resourceId === id) : [];
        const policy = policies.length === 1 ? policies[0] : undefined;
        const readable = policy && policy.current && policy.target.path && !policy.target.missing &&
          samePath(review.webUrl, target.url) && nativePath && samePath(policy.target.path, nativePath) &&
          canonical(policy.desired) === canonical(resource.itemPrivacy);
        add('security.itemPrivacy', kind, id, name, url,
          readable ? canonical(policy.current) === canonical(resource.itemPrivacy) ? 'conforming' : 'nonconforming' : 'not verified',
          readable ? 'Native list item policy: ' + JSON.stringify(policy.current) : 'List privacy evidence is missing, unreadable or not bound to this destination.',
          'List policy: ' + JSON.stringify(resource.itemPrivacy) + '. Own means Created By; Manage Lists bypasses this setting.',
          'Review native security explicitly before applying changes; verify imported Author identities.');
      }
      privateFolders.forEach(definition => {
        const folders = review && review.folders ? review.folders.filter(candidate => candidate.definition.id === definition.id) : [];
        const folder = folders.length === 1 ? folders[0] : undefined;
        const folderUrl = mapped.length === 1 ? new URL(mapped[0].url, target.url.replace(/\/$/, '') + '/').pathname.replace(/\/$/, '') + '/' + definition.name : '';
        let readable = !!folder && folder.evidenceComplete === true && samePath(review.webUrl, target.url) && canonical(folder.definition) === canonical(definition) &&
          !!folder.owner && !!nativePath && samePath(folder.url, folderUrl) &&
          folder.target.path.toLowerCase().indexOf(nativePath.toLowerCase() + '/items(') === 0;
        const expected: SecurityAssignment[] = [];
        const grant = (principalId: number, title: string, permission: string): void => {
          const role = review.roles.filter(candidate => candidate.permission === permission && !!candidate.native && !candidate.create);
          if (!principalId || role.length !== 1) { readable = false; return; }
          try { validateSolutionSecurityRole(role[0].native, role[0].permission); } catch (error) { readable = false; return; }
          let entry = expected.filter(row => row.principalId === principalId)[0];
          if (!entry) { entry = { principalId, title, roleIds: [] }; expected.push(entry); }
          if (entry.roleIds.indexOf(role[0].native.Id) < 0) { entry.roleIds.push(role[0].native.Id); }
        };
        if (readable) {
          grant(review.administrator.id, review.administrator.title, 'FullControl');
          grant(folder.owner.Id, folder.owner.Title, definition.ownerPermission);
          definition.reviewerGroupIds.forEach(groupId => {
            const groups = review.groups.filter(group => group.logicalId === groupId && !!group.native && !group.create);
            if (groups.length !== 1 || target.groupMappings[groupId] !== groups[0].native.Id) { readable = false; return; }
            grant(groups[0].native.Id, groups[0].name, definition.reviewerPermission);
          });
        }
        const owned = folder && folder.claim && folder.owner && folder.claim.solutionId === solution.id &&
          folder.claim.folderId === definition.id && folder.claim.resourceId === definition.resourceId &&
          folder.claim.url === folder.url && folder.claim.nativePath === folder.target.path && canonical(folder.claim.owner) === canonical(folder.owner);
        const correct = readable && owned && folder.exists && folder.unique && folder.children.length === 0 &&
          securityAssignmentsEqual(folder.current, expected);
        if (correct) {
          const item = folder.target.path.match(/\/items\(([1-9][0-9]*)\)$/);
          if (item) { verifiedPrivateChildren.push(Number(item[1])); }
          expected.forEach(assignment => {
            if (verifiedPrivatePrincipals.indexOf(assignment.principalId) < 0) { verifiedPrivatePrincipals.push(assignment.principalId); }
          });
        }
        add('security.privateFolder.' + definition.id, kind, id, name + ' / ' + definition.name, folder ? folder.url : url,
          !readable ? 'not verified' : correct ? 'conforming' : 'nonconforming',
          !readable ? 'Private folder identity, owner or complete ACL evidence was not verified.' :
            'Owned: ' + !!owned + '; exists: ' + folder.exists + '; unique: ' + folder.unique +
            '; unique descendants: ' + folder.children.join(', ') + '; ACL: ' + JSON.stringify(folder.current),
          'Destination-local explicit owner, explicit reviewer groups and applying administrator only; no unique descendant exceptions.',
          'Review folder ownership, exact ACL and descendants; Analyze never adopts, creates or repairs folders.');
      });
      if (!profile && (resource && resource.itemPrivacy || privateFolders.length)) { return; }
      const scopes = review ? review.scopes.filter(value => value.target.kind === kind && value.target.objectId === id) : [];
      const scope = scopes.length === 1 ? scopes[0] : undefined;
      const messages: string[] = [];
      let outcome: VerificationOutcome = 'conforming';
      const fail = (message: string, state: VerificationOutcome = 'not verified'): void => {
        messages.push(message); outcome = combine([outcome, state]);
      };
      if (!profile || !securityEvidence || !review || !scope) { fail('Saved profile and complete live scope/group/ACL evidence are required; design alone is not verification.'); } else {
        if (!samePath(review.webUrl, target.url) || canonical(scope.profile) !== canonical(profile)) { fail('Security review target/profile does not match the saved design.'); }
        const resourceBinding = target.bindings.filter(value => value.resourceId === id);
        const pageBinding = target.pages.filter(value => value.pageId === id);
        const expectedPath = kind === 'resource' ? resourceBinding.length === 1 ?
          '/web/lists(guid\'' + resourceBinding[0].listId + '\')' : '' :
          pageBinding.length === 1 ? pageBinding[0].securityPath : '';
        if (!expectedPath || !samePath(scope.target.path, expectedPath)) { fail('Native security scope does not match the physical binding.'); }
        review.blockers.forEach(message => fail(message));
        if (!scope.target.path || scope.target.missing) { fail('Native permission scope is missing.', 'nonconforming'); }
        if (!scope.unique) { fail('Permissions are inherited, not a verified solution-specific group ACL.', 'nonconforming'); }
        if (!securityEvidence.descendantsComplete) { fail('Unique descendant inspection is incomplete.'); }
        const unreviewedChildren = scope.children.filter(child => verifiedPrivateChildren.indexOf(child) < 0);
        if (unreviewedChildren.length) { fail('Unique descendants require manual ACL review: ' + unreviewedChildren.join(', ')); }
        const desired: { id: number; role: number }[] = [];
        let desiredComplete = true;
        profile.grants.forEach(grant => {
          const logical = solution.security.groups.filter(value => value.id === grant.groupId)[0];
          const group = review.groups.filter(value => value.logicalId === grant.groupId)[0];
          const role = review.roles.filter(value => value.permission === grant.permission)[0];
          if (!logical || !group || !group.native || group.create || group.native.PrincipalType !== 8 ||
              group.native.Title !== securityGroupName(solution, logical) ||
              target.groupMappings[grant.groupId] !== group.native.Id || !role || !role.native || role.create) {
            desiredComplete = false;
            fail('Group identity/name/mapping or native role not verified: ' + grant.groupId); return;
          }
          try { validateSolutionSecurityRole(role.native, grant.permission); } catch (error) {
            desiredComplete = false; fail(error.message, 'nonconforming'); return;
          }
          desired.push({ id: group.native.Id, role: role.native.Id });
          if (!scope.current.some(value => value.principalId === group.native.Id && value.roleIds.indexOf(role.native.Id) >= 0)) {
            fail('Required native group grant is absent: ' + group.name + ' / ' + grant.permission, 'nonconforming');
          }
        });
        scope.current.forEach(assignment => {
          let roleIds = assignment.roleIds;
          if (review.limitedAccessRole && verifiedPrivatePrincipals.indexOf(assignment.principalId) >= 0) {
            try {
              validatePrivateFolderLimitedAccessRole(review.limitedAccessRole);
              roleIds = roleIds.filter(roleId => roleId !== review.limitedAccessRole.Id);
            } catch (error) { fail(error.message); }
            if (!roleIds.length) { messages.push('Native Limited Access ancestor traversal only: ' + assignment.title + '.'); return; }
          }
          const principalKind = securityEvidence.principalKinds[String(assignment.principalId)];
          if (principalKind === 'administrator' && securityEvidence.retainedAdministratorIds.indexOf(assignment.principalId) >= 0) {
            messages.push('Retained administrator: ' + assignment.title + ' (' + assignment.principalId + ').'); return;
          }
          if (!principalKind) { fail('Principal type not verified: ' + assignment.title); return; }
          if (principalKind !== 'group') { fail('Unintended direct end-user grant: ' + assignment.title, 'nonconforming'); return; }
          if (!desiredComplete) { fail('Cannot classify additional group/role grants until the desired native mappings are verified: ' + assignment.title); return; }
          if (roleIds.some(roleId => !desired.some(value => value.id === assignment.principalId && value.role === roleId))) {
            fail('Additional end-user group/role grant requires manual review: ' + assignment.title, 'nonconforming');
          }
        });
        messages.push('Inheritance: ' + (scope.unique ? 'unique' : 'inherited') + '; unique descendants: ' + scope.children.join(', ') +
          '; actual ACL: ' + scope.current.map(value => value.title + ' [' + value.principalId + '] roles ' + value.roleIds.join('/')).join('; '));
      }
      add('security.groups', kind, id, name, url, outcome, messages.join('\n'),
        profile ? 'Observed group grants match saved profile ' + profile.name + ' (' + profile.mode + '), with separately identified retained administrators.' :
          'A saved desired group-based security profile.',
        'Review native groups, direct grants, inherited ACLs and unique descendants; no ACL changes are performed.');
    };
    dependencies('solution', solution.id, solution.name, target.url);
    if (solutionAssets(solution).length) {
      const folder = current && observed.assetFolder;
      const expected = solutionAssetFolder(solution, target.url);
      const correctFolder = folder && folder.url.toLowerCase() === expected.toLowerCase();
      add('assets.folder', 'solution', solution.id, solution.name, folder ? folder.url : expected,
        folder && (folder.state === 'conflict' || !correctFolder) ? 'nonconforming' :
          folder && correctFolder && folder.state === 'verified' ? 'conforming' : 'not verified',
        folder ? folder.reason : 'Destination solution assets folder and ownership were not verified.',
        'Solution-owned assets folder following the solution Prefix/Suffix convention: ' + expected,
        'Review folder ownership, naming and access before adding or deploying assets. Analyze never creates, adopts or renames folders.');
    }
    solutionAssets(solution).forEach(asset => {
      const assets = current ? (observed.assetObservations || []).filter(value => value.documentId === asset.id) : [];
      const actual = assets.length === 1 ? assets[0] : undefined;
      const expected = pageAssetTarget(solution, asset, target.url);
      const correctPath = actual && actual.url.toLowerCase() === expected.toLowerCase();
      add('assets.naming', 'solution', asset.id, asset.name, actual ? actual.url : '',
        actual ? correctPath ? 'conforming' : 'nonconforming' : 'not verified',
        actual ? 'Observed asset URL: ' + actual.url : 'No destination asset URL was observed.',
        'Solution folder and immutable content filename: ' + expected,
        'Use the solution-owned destination folder and captured immutable filename; do not rename native files automatically.');
      add('assets.integrity', 'solution', asset.id, asset.name, actual ? actual.url : '',
        actual && (actual.state === 'conflict' || actual.state === 'verified' && !correctPath) ? 'nonconforming' :
          actual && actual.state === 'verified' && correctPath ? 'conforming' : 'not verified',
        actual ? actual.reason : 'Destination asset file and immutable SHA256 were not verified.',
        'One readable destination asset with bytes matching the saved immutable SHA256.',
        'Review missing, inaccessible or changed asset files before manually deploying; Analyze never writes files.');
      const references = current ? (observed.assetReferences || []).filter(value => value.documentId === asset.id) : [];
      const reference = references.length === 1 ? references[0] : undefined;
      let warnings: string[] = [];
      try { warnings = reference ? assetReferenceWarnings(solution, target.url, [reference]) : []; } catch (error) {
        warnings.push(error.message || String(error));
      }
      add('assets.references', 'solution', asset.id, asset.name, actual ? actual.url : '',
        !reference || !reference.complete ? 'not verified' : warnings.length ? 'nonconforming' : 'conforming',
        reference ? (!reference.complete ? 'Supported immutable asset reference inspection is incomplete. ' : '') +
          (warnings.join('\n') || (reference.complete ? 'No unresolved dependencies in the supported immutable asset inspection.' : 'Manual review is required.')) :
          'Immutable source asset reference inspection is not available.',
        'Supported CSS/HTML/JSON/source references resolve to the destination asset mappings; dynamic code requires manual review.',
        'Review and update asset contents through the supported immutable upload/capture workflow; contents are never automatically rewritten.',
        reference ? reference.references : []);
    });
    solution.resources.forEach(resource => {
      const bindings = target.bindings.filter(value => value.resourceId === resource.id);
      const binding = bindings.length === 1 ? bindings[0] : undefined;
      const pending = (target.pendingBindings || []).filter(value => value.resourceId === resource.id);
      const observationBinding = pending.length === 1 ? pending[0] : binding;
      const live = current && observationBinding ? (observed.resources || []).filter(value =>
        value.id.toLowerCase() === observationBinding.listId.toLowerCase()) : undefined;
      const actual = live && live.length === 1 ? live[0] : undefined;
      const conventional: ResourceDefinition = { ...resource };
      delete conventional.titleOverride;
      const expectedTitle = resourceTitle(solution, conventional);
      const expectedUrl = webPath(target) + '/' + suggestedResourceUrl(solution, conventional);
      const url = actual ? actual.url : observationBinding ? observationBinding.url : '';
      const inspected = current && (observed.resourcesComplete || (observed.inspectedResourceIds || []).indexOf(resource.id) >= 0);
      add('naming.resource', 'resource', resource.id, actual ? actual.title : resourceTitle(solution, resource), url,
        !inspected ? 'not verified' : !actual ? 'nonconforming' :
          actual.title === expectedTitle && samePath(actual.url, expectedUrl) && actual.kind === resource.kind ? 'conforming' : 'nonconforming',
        actual ? actual.title + '; ' + actual.url + '; ' + actual.kind : 'Bound native resource not verified.',
        expectedTitle + '; ' + expectedUrl + '; ' + resource.kind,
        'Plan manual naming/reference remediation if required; preserve original names/URLs during acquisition.');
      registration('resource', resource.id, binding ? binding.listId : '', resource.name, url);
      security('resource', resource.id, resource.name, url);
      dependencies('resource', resource.id, resource.name, url);
      const missingLookups = resource.fields.filter(field => field.type === 'Lookup' &&
        !solution.resources.some(value => value.id === field.lookupResourceId));
      add('references.schema', 'resource', resource.id, resource.name, url, missingLookups.length ? 'nonconforming' : 'conforming',
        missingLookups.length ? missingLookups.map(field => field.internalName + ' -> ' + field.lookupResourceId).join('; ') :
          'Saved lookup logical targets resolve inside this definition.',
        'Resolvable saved schema references; live reference checks are separate.',
        'Resolve missing logical lookup targets manually; no schema writes are performed.');
    });
    solution.pages.forEach(page => {
      const bindings = target.pages.filter(value => value.pageId === page.id);
      const binding = bindings.length === 1 ? bindings[0] : undefined;
      const pages = current ? (observed.pages || []).filter(value => value.id === page.id) : undefined;
      const actual = pages && pages.length === 1 ? pages[0] : undefined;
      const url = actual ? actual.serverRelativeUrl : binding ? binding.url : '';
      const filename = page.serverRelativeUrl.slice(page.serverRelativeUrl.lastIndexOf('/') + 1);
      const expectedUrl = webPath(target) + '/SitePages/' + (solution.pageFolder || '[missing solution folder]') + '/' + filename;
      const inspected = current && (observed.pagesComplete || (observed.inspectedPageIds || []).indexOf(page.id) >= 0);
      add('pages.folder-name', 'page', page.id, page.title, url,
        !inspected ? 'not verified' : !!actual && !!solution.pageFolder &&
          /^[A-Za-z0-9][A-Za-z0-9_-]{0,99}\.aspx$/i.test(filename) && samePath(url, expectedUrl) ? 'conforming' : 'nonconforming',
        actual ? actual.title + '; ' + url : 'Registered native page not verified.', 'Page filename and solution folder: ' + expectedUrl,
        'Review the expected solution folder and filename and all known references before any manual move.');
      registration('page', page.id, binding ? binding.nativeId : '', page.title, url);
      security('page', page.id, page.title, url);
      dependencies('page', page.id, page.title, url);
      const livePages = current && observed.livePages ? observed.livePages.filter(value => value.id === page.id) : [];
      const portability = pagePortabilityFindings(page, solution, livePages.length === 1 ? livePages[0] : undefined);
      portability.forEach((finding, index) => add('portability.' + index, 'page', page.id, page.title, url,
        finding.outcome, finding.path + ': ' + finding.reason, finding.expected, finding.action, finding.references));
      evaluatePageControlVersions(page, current ? observed.controlCatalog : undefined).forEach((finding, index) => {
        add('controls.version.' + index, 'page', page.id, page.title, url,
          finding.status === 'matched' ? 'conforming' : finding.status === 'unverified' ? 'not verified' : 'nonconforming',
          finding.title + ': ' + finding.message + '; required: ' + finding.requiredVersion + '; destination: ' + finding.targetVersion,
          'Installed component version matches this page’s saved source manifest baseline.',
          'Review the package version manually; Analyze does not install, upgrade or deploy controls.', [finding.id]);
        if (finding.status === 'higher') { findings[findings.length - 1].severity = 'warning'; }
      });
      const limitations = (page.snapshot ? page.snapshot.issues : []).slice();
      const references: string[] = [];
      try {
        limitations.push(...pageMarkup(page.canvas).issues);
        pageInventory(page, solution).forEach(control => {
          limitations.push(...control.issues);
          control.references.forEach(reference => {
            references.push(control.id + ': ' + reference.path + ' = ' + reference.value + ' (' + reference.status + ')');
            if (reference.status !== 'Confirmed') { limitations.push('Captured reference needs manual review: ' + reference.value + ' (' + reference.status + ')'); }
          });
        });
      } catch (error) { limitations.push('Captured control settings could not be inspected: ' + (error.message || String(error))); }
      add('references.captured', 'page', page.id, page.title, url, limitations.length ? 'not verified' : 'conforming',
        limitations.length ? limitations.join('\n') : 'No unresolved references found in supported saved captured settings; not exhaustive URL discovery.',
        'Supported captured settings without unresolved references or known unsupported dependencies.',
        'Manually inspect scripts, custom controls, external consumers and unsupported settings; re-capture reviewed supported settings.', references);
    });
    const targetOutcome = combine(findings.map(value => value.outcome));
    return { target, status: management, outcome: targetOutcome,
      evidenceState: current ? 'current' : observed ? 'stale' : 'missing', observedAt: observed ? observed.observedAt : '',
      findings, exclusions: observed ? observed.exclusions.slice() : [] } as TargetAnalysis;
  });
  const solutionOutcome = combine(results.map(value => value.outcome));
  return { solutionId: solution.id, status: management, outcome: solutionOutcome, targets: results,
    reasons: !results.length ? ['Not verified: no configured active deployment target.'] :
      results.filter(value => value.outcome !== 'conforming').map(value => value.target.url + ': ' + value.outcome) };
}

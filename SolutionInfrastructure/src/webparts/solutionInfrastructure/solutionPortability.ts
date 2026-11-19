import { PageRegistration, SolutionDefinition, solutionAssets } from './engine';
import { pageInventory, pageMarkup } from './pagePortability';

export interface PortabilityFinding {
  path: string; reason: string; outcome: 'nonconforming' | 'not verified';
  expected: string; action: string; references: string[];
}
/** Bounded property inspection; unsupported/dynamic values are never certified portable. */
export function pagePortabilityFindings(saved: PageRegistration, solution: SolutionDefinition, live?: PageRegistration): PortabilityFinding[] {
  const findings: PortabilityFinding[] = [];
  const add = (path: string, reason: string, value: string, unknown: boolean = false): void => {
    findings.push({ path, reason, outcome: unknown ? 'not verified' : 'nonconforming',
      expected: 'Portable logical resource/asset references resolved independently for each destination.',
      action: 'Review ' + path + ' and replace source-specific values through the supported capture/mapping workflow; reanalyze. No automatic changes.',
      references: value ? [value] : [] });
  };
  const inspect = (page: PageRegistration, scope: string): void => {
    let sourcePath = '';
    try { sourcePath = new URL(saved.sourceWeb).pathname.replace(/\/$/, '').toLowerCase(); } catch (error) {
      add(scope + '.sourceWeb', 'Source web identity is unavailable.', saved.sourceWeb, true);
    }
    const visit = (value: Object, path: string, depth: number): void => {
      if (depth > 16) { add(path, 'Property nesting exceeds inspection coverage.', '', true); return; }
      if (typeof value === 'string') {
        if (/^\s*[\[{]/.test(value)) {
          try { visit(JSON.parse(value), path, depth + 1); } catch (error) { add(path, 'Serialized or dynamic configuration cannot be verified.', value, true); }
          return;
        }
        if (/\{\{|\$\{|javascript:|<script\b/i.test(value)) { add(path, 'Dynamic or executable configuration requires manual review.', value, true); }
        const urls = value.match(/https?:\/\/[^\s"'<>]+|\/(?:[A-Za-z0-9_%.-]+\/)+[^\s"'<>]*/ig) || [];
        urls.forEach(url => {
          if (/^https?:\/\//i.test(url)) { add(path, 'Hard-coded absolute URL is destination-specific or external.', url); } else if (sourcePath && (url.toLowerCase() === sourcePath || url.toLowerCase().indexOf(sourcePath + '/') === 0)) {
            add(path, 'Hard-coded source-web server-relative URL does not follow destination mappings.', url);
          } else { add(path, 'Server-relative URL needs destination and dependency verification.', url, true); }
        });
      } else if (Array.isArray(value)) { value.forEach((entry, index) => visit(entry, path + '[' + index + ']', depth + 1)); } else if (value && typeof value === 'object') {
        const members = value as { [key: string]: Object };
        Object.keys(members).forEach(key => visit(members[key], path + '.' + key, depth + 1));
      }
    };
    try {
      const markup = pageMarkup(page.canvas, page.snapshot ? page.snapshot.layout : '');
      markup.issues.forEach(issue => add(scope + '.canvas', issue, '', true));
      markup.references.forEach((reference, index) => visit(reference, scope + '.markup.references[' + index + ']', 0));
      markup.controls.forEach((control, index) => {
        const path = scope + '.controls[' + (control.instanceId || index) + ']';
        visit(control.properties, path + '.properties', 0);
        visit(control.serverProcessedContent, path + '.serverProcessedContent', 0);
        add(path, 'Control code and hidden dependencies are outside supported property inspection.', control.id, true);
      });
      pageInventory(page, solution).forEach(control => {
        control.issues.forEach(issue => add(scope + '.controls[' + control.instanceId + ']', issue, '', true));
        control.references.forEach(reference => add(scope + '.controls[' + control.instanceId + '].' + reference.path,
          'Hard-coded native resource ID/name/URL (' + reference.status + ') requires portable mapping review.', reference.value,
          reference.status !== 'Confirmed' && reference.status !== 'NameMatch'));
      });
    } catch (error) { add(scope + '.canvas', 'Page properties could not be inspected: ' + (error.message || String(error)), '', true); }
  };
  inspect(saved, 'saved');
  if (live) { inspect(live, 'live'); } else { add('live.canvas', 'Current live page/control properties were not supplied.', '', true); }
  (saved.snapshot ? saved.snapshot.assets : []).forEach((asset, index) => {
    const matches = solutionAssets(solution).filter(document => document.id === asset.documentId);
    if (matches.length !== 1) { add('saved.snapshot.assets[' + index + ']', 'Saved asset/source reference has no unique manifest asset.', asset.sourceUrl); }
  });
  return findings;
}

import { SolutionDefinition, SolutionDocument, documentExtension, solutionAssets } from './engine';
import { pageAssetTarget } from './pagePortability';
export { solutionAssetFolder } from './pagePortability';

export interface AssetReferences { documentId: string; references: string[]; complete: boolean; errors: string[]; }
export interface AssetFolderObservation {
  url: string; state: 'verified' | 'not verified' | 'conflict'; reason: string;
}
export interface AssetDeploymentPlan {
  target: string; targetScope?: string; solution: SolutionDefinition; folder: string;
  folderObservation?: AssetFolderObservation;
  assets: { document: SolutionDocument; url: string; exists: boolean; state?: 'verified' | 'not verified' | 'conflict'; reason?: string;
    sourceState?: 'saved' | 'pending' | 'not verified' }[];
  references: AssetReferences[]; blockers: string[]; warnings: string[]; fingerprint: string;
}
export function decodeAssetText(bytes: Uint8Array): string {
  let encoded = '';
  for (let index = 0; index < bytes.length; index++) { encoded += '%' + ('0' + bytes[index].toString(16)).slice(-2); }
  return decodeURIComponent(encoded);
}
export function inspectAssetReferences(document: SolutionDocument, bytes: Uint8Array): AssetReferences {
  const result: AssetReferences = { documentId: document.id, references: [], complete: true, errors: [] };
  if (['html', 'htm', 'css', 'json', 'txt', 'svg', 'xml'].indexOf(documentExtension(document.name)) < 0) { return result; }
  if (bytes.length > 1000000) {
    result.complete = false; result.errors.push('Text dependency inspection is limited to 1 MB per asset.'); return result;
  }
  let text: string;
  try { text = decodeAssetText(bytes); } catch (error) {
    result.complete = false; result.errors.push('Asset text is not valid UTF-8.'); return result;
  }
  const add = (value: string): void => {
    if (value && value.charAt(0) !== '#' && !/^data:/i.test(value) && result.references.indexOf(value) < 0) {
      if (result.references.length < 500) { result.references.push(value); } else {
        result.complete = false;
        if (!result.errors.length) { result.errors.push('Asset dependency inspection exceeded 500 references.'); }
      }
    }
  };
  if (/<script\b|javascript:|\{\{|\$\{/i.test(text) ||
      ['xml', 'svg'].indexOf(documentExtension(document.name)) >= 0 && /<!DOCTYPE\b|<!ENTITY\b/i.test(text)) {
    result.complete = false; result.errors.push('Active or dynamically generated asset references require manual review; no code was executed.');
  }
  const pattern = /(?:\b(?:src|href)\s*=\s*["']([^"']+)["']|url\(\s*["']?([^"')\s]+)["']?\s*\)|@import\s+["']([^"']+)["']|https?:\/\/[^\s"'<>\\]+)/gi;
  const referenceText = ['html', 'htm', 'svg', 'xml'].indexOf(documentExtension(document.name)) >= 0 ?
    text.replace(/\sxmlns(?::[A-Za-z_][\w.-]*)?\s*=\s*(?:"[^"]*"|'[^']*')/gi, '') : text;
  let match: RegExpExecArray;
  while (match = pattern.exec(referenceText)) { add(match[1] || match[2] || match[3] || match[0]); }
  if (documentExtension(document.name) === 'json') {
    const visit = (value: Object, depth: number): void => {
      if (depth > 16) {
        result.complete = false;
        const message = 'JSON asset nesting exceeds the inspection depth.';
        if (result.errors.indexOf(message) < 0) { result.errors.push(message); }
        return;
      }
      if (typeof value === 'string') {
        if (/^(?:https?:|\/|\.\/|\.\.\/)|\.(?:png|jpe?g|gif|webp|svg|ico|html?|css|json|xml)(?:[?#].*)?$/i.test(value)) { add(value); }
      } else if (value && typeof value === 'object') {
        const members = value as { [key: string]: Object };
        Object.keys(members).forEach(key => visit(members[key], depth + 1));
      }
    };
    try { visit(JSON.parse(text), 0); } catch (error) { result.complete = false; result.errors.push('JSON asset could not be inspected: ' + error.message); }
  }
  return result;
}
export function assetReferenceWarnings(solution: SolutionDefinition, target: string, observations: AssetReferences[]): string[] {
  const assets = solutionAssets(solution);
  const warnings: string[] = [];
  observations.forEach(observation => {
    const document = assets.filter(value => value.id === observation.documentId)[0];
    if (!document) { throw new Error('Asset dependency observation does not match the solution.'); }
    observation.errors.forEach(error => warnings.push(document.name + ': Not Verified - ' + error));
    observation.references.forEach(reference => {
      const matched = assets.filter(value => reference === value.sourceUrl || reference === value.name ||
        reference === pageAssetTarget(solution, value, target))[0];
      if (!matched || reference !== pageAssetTarget(solution, matched, target)) {
        warnings.push(document.name + (documentExtension(document.name) === 'txt' ? ': review link inside this file "' : ': review potential dependency "') + reference + '"' +
          (matched ? '; use destination-relative asset URL ' + pageAssetTarget(solution, matched, target) : '; not resolved to a solution-owned destination asset') +
          '. Asset contents are not automatically rewritten.');
      }
    });
  });
  return warnings;
}

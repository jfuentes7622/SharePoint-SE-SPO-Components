import { PageRegistration } from './engine';
import { AvailablePageControl } from './pagePortability';

export interface ControlVersionFinding {
  id: string; title: string; pageId: string; pageTitle: string; requiredVersion: string; targetVersion: string;
  status: 'matched' | 'missing' | 'lower' | 'higher' | 'unverified'; message: string;
}
interface Version { numbers: number[]; prerelease: string[]; }
function version(value: string): Version {
  const match = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)(?:\.(0|[1-9]\d*))?(?:-([0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*))?(?:\+[0-9A-Za-z-]+(?:\.[0-9A-Za-z-]+)*)?$/.exec(value);
  if (!match) { return undefined; }
  const numbers = [match[1], match[2], match[3], match[4] || '0'].map(Number);
  const prerelease = match[5] ? match[5].split('.') : [];
  if (numbers.some(part => part > 9007199254740991) || prerelease.some(part => /^\d+$/.test(part) &&
      (part.length > 1 && part.charAt(0) === '0' || Number(part) > 9007199254740991))) { return undefined; }
  return { numbers, prerelease };
}
function compare(left: Version, right: Version): number {
  for (let index = 0; index < 4; index++) {
    if (left.numbers[index] !== right.numbers[index]) { return left.numbers[index] < right.numbers[index] ? -1 : 1; }
  }
  if (!left.prerelease.length || !right.prerelease.length) {
    return left.prerelease.length === right.prerelease.length ? 0 : left.prerelease.length ? -1 : 1;
  }
  for (let index = 0; index < Math.max(left.prerelease.length, right.prerelease.length); index++) {
    const a = left.prerelease[index]; const b = right.prerelease[index];
    if (a === b) { continue; }
    if (a === undefined || b === undefined) { return a === undefined ? -1 : 1; }
    const numericA = /^\d+$/.test(a); const numericB = /^\d+$/.test(b);
    return numericA && numericB ? Number(a) < Number(b) ? -1 : 1 :
      numericA !== numericB ? numericA ? -1 : 1 : a < b ? -1 : 1;
  }
  return 0;
}
export function evaluatePageControlVersions(page: PageRegistration, catalog?: AvailablePageControl[]): ControlVersionFinding[] {
  return page.componentIds.map(id => {
    const required = page.snapshot && (page.snapshot.controls || []).filter(control => control.id.toLowerCase() === id.toLowerCase())[0];
    const installed = catalog && catalog.filter(control => control.id.toLowerCase() === id.toLowerCase());
    const target = installed && installed.length === 1 ? installed[0] : undefined;
    const baseline = required && version(required.version);
    const observed = target && version(target.version);
    let status: ControlVersionFinding['status'] = 'unverified';
    let detail = 'Version could not be verified. Recapture the source page or restore access to a valid component catalog.';
    if (catalog && !installed.length) { status = 'missing'; detail = 'Web part is not available on this destination.'; } else if (baseline && observed && installed.length === 1) {
      const difference = compare(observed, baseline);
      status = difference < 0 ? 'lower' : difference > 0 ? 'higher' : 'matched';
      detail = status === 'lower' ? 'Destination version is below the captured requirement.' :
        status === 'higher' ? 'Destination version is newer. Compatibility with the captured page requires review.' :
        'Destination version matches the captured requirement.';
    }
    const title = required && required.title || target && target.title || id;
    return { id: id.toLowerCase(), title, pageId: page.id, pageTitle: page.title,
      requiredVersion: required && required.version || '', targetVersion: target && target.version || '', status,
      message: page.title + ': ' + title + ' (' + id + '). ' + detail +
        ' Captured: ' + (required && required.version || 'Not Verified') + '; destination: ' + (target && target.version || 'Not Verified') + '.' };
  });
}

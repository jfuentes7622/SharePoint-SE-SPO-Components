import { clone, equal } from './engine';
import { sha256 } from 'js-sha256';

export interface ThemeTokens { [name: string]: string | number; }
export interface ThemeDefinition { formatVersion: number; id: string; name: string; revision: number; tokens: ThemeTokens; }
export interface ThemeCatalog { formatVersion: number; revision: number; activeThemeId: string; themes: ThemeDefinition[]; }
export interface SolutionTheme {
  formatVersion: number; solutionId: string; revision: number; base: ThemeDefinition; overrides: ThemeTokens;
}
export interface ResolvedTheme {
  formatVersion: number; solutionId: string; themeId: string; themeRevision: number;
  configurationRevision: number; tokens: ThemeTokens; fingerprint: string;
}
export interface ThemeRelease { formatVersion: number; solutionId: string; releaseId: string; theme: ResolvedTheme; }
export const themeTokenDefaults: ThemeTokens = {
  primaryColor: '#0078D4', backgroundColor: '#FFFFFF', surfaceColor: '#F3F2F1',
  textColor: '#323130', secondaryTextColor: '#605E5C', borderColor: '#8A8886',
  errorColor: '#A4262C', fontFamily: 'Segoe UI', fontSize: 14, headingSize: 20,
  controlHeight: 36, padding: 8, gap: 6, borderRadius: 2
};
function keys(value: Object, allowed: string[], label: string): void {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
      Object.keys(value).some(key => allowed.indexOf(key) < 0)) { throw new Error('Invalid or unsupported ' + label + ' properties.'); }
}
function identity(value: string): void {
  if (typeof value !== 'string' || !/^[a-z0-9][a-z0-9_-]{0,63}$/i.test(value) ||
      /^(?:constructor|prototype)$/i.test(value)) { throw new Error('Invalid theme identity.'); }
}
function revision(value: number): void {
  if (typeof value !== 'number' || !isFinite(value) || Math.floor(value) !== value || value < 0 || value > 2147483646) {
    throw new Error('Theme revision must be a nonnegative integer.');
  }
}
export function validateThemeTokens(value: ThemeTokens, partial: boolean = false): void {
  const names = Object.keys(themeTokenDefaults);
  keys(value, names, 'theme token');
  if (!partial && names.some(name => value[name] === undefined)) { throw new Error('A complete theme token set is required.'); }
  Object.keys(value).forEach(name => {
    const token = value[name];
    if (/Color$/.test(name)) {
      if (typeof token !== 'string' || !/^#[a-f0-9]{6}$/i.test(token)) { throw new Error(name + ' requires a six-digit hexadecimal color.'); }
    } else if (name === 'fontFamily') {
      if (['Segoe UI', 'Arial', 'Calibri', 'Tahoma', 'Verdana'].indexOf(String(token)) < 0 || typeof token !== 'string') {
        throw new Error('Choose a supported theme font family.');
      }
    } else {
      const minimum = name === 'fontSize' || name === 'headingSize' ? 8 : name === 'controlHeight' ? 24 : 0;
      const maximum = name === 'controlHeight' ? 96 : name === 'borderRadius' ? 32 : 64;
      if (typeof token !== 'number' || !isFinite(token) || Math.floor(token) !== token || token < minimum || token > maximum) {
        throw new Error(name + ' must be an integer from ' + minimum + ' to ' + maximum + '.');
      }
    }
  });
}
export function validateTheme(value: ThemeDefinition): void {
  keys(value, ['formatVersion', 'id', 'name', 'revision', 'tokens'], 'theme');
  if (value.formatVersion !== 1) { throw new Error('Unsupported theme format version.'); }
  identity(value.id); revision(value.revision);
  if (typeof value.name !== 'string' || !value.name.trim() || value.name.length > 120 || /[\x00-\x1f]/.test(value.name)) {
    throw new Error('Theme Name requires 1-120 characters without control characters.');
  }
  validateThemeTokens(value.tokens);
}
export function defaultThemeCatalog(): ThemeCatalog {
  return { formatVersion: 1, revision: 0, activeThemeId: 'sim-default-theme',
    themes: [{ formatVersion: 1, id: 'sim-default-theme', name: 'Default Theme', revision: 0, tokens: clone(themeTokenDefaults) }] };
}
export function validateThemeCatalog(value: ThemeCatalog): void {
  keys(value, ['formatVersion', 'revision', 'activeThemeId', 'themes'], 'theme catalog');
  if (value.formatVersion !== 1 || !Array.isArray(value.themes) || !value.themes.length || value.themes.length > 50) {
    throw new Error('Theme catalog requires 1-50 supported themes.');
  }
  revision(value.revision); identity(value.activeThemeId);
  value.themes.forEach((theme, index) => {
    validateTheme(theme);
    if (value.themes.some((other, before) => before < index && other.id.toLowerCase() === theme.id.toLowerCase())) {
      throw new Error('Duplicate theme identity.');
    }
  });
  if (!value.themes.some(theme => theme.id === value.activeThemeId)) { throw new Error('Choose an existing active global theme.'); }
}
export function advanceThemeCatalog(value: ThemeCatalog, before: ThemeCatalog): ThemeCatalog {
  validateThemeCatalog(value); validateThemeCatalog(before);
  if (value.revision !== before.revision) { throw new Error('Theme catalog changed. Reload before saving.'); }
  const next = clone(value); next.revision++;
  next.themes.forEach(theme => {
    const previous = before.themes.filter(candidate => candidate.id === theme.id)[0];
    if (previous && theme.revision !== previous.revision) { throw new Error('Theme revision changed. Reload before saving.'); }
    theme.revision = previous ? previous.revision + (equal(previous, theme) ? 0 : 1) : 1;
  });
  validateThemeCatalog(next);
  return next;
}
export function initialSolutionTheme(solutionId: string, catalog: ThemeCatalog): SolutionTheme {
  identity(solutionId); validateThemeCatalog(catalog);
  return { formatVersion: 1, solutionId, revision: 0,
    base: clone(catalog.themes.filter(theme => theme.id === catalog.activeThemeId)[0]), overrides: {} };
}
export function validateSolutionTheme(value: SolutionTheme, solutionId: string): void {
  keys(value, ['formatVersion', 'solutionId', 'revision', 'base', 'overrides'], 'solution theme');
  identity(solutionId);
  if (value.formatVersion !== 1 || value.solutionId !== solutionId) { throw new Error('Solution theme identity/version does not match.'); }
  revision(value.revision); validateTheme(value.base); validateThemeTokens(value.overrides, true);
}
export function resolveTheme(value: SolutionTheme): ResolvedTheme {
  validateSolutionTheme(value, value.solutionId);
  const tokens: ThemeTokens = {};
  Object.keys(themeTokenDefaults).forEach(name => tokens[name] = value.overrides[name] === undefined ? value.base.tokens[name] : value.overrides[name]);
  const result = { formatVersion: 1, solutionId: value.solutionId, themeId: value.base.id,
    themeRevision: value.base.revision, configurationRevision: value.revision, tokens };
  return { ...result, fingerprint: sha256(JSON.stringify(result)) };
}
export function validateResolvedTheme(value: ResolvedTheme, solutionId: string): void {
  keys(value, ['formatVersion', 'solutionId', 'themeId', 'themeRevision', 'configurationRevision', 'tokens', 'fingerprint'], 'resolved theme');
  identity(solutionId); identity(value.themeId); revision(value.themeRevision); revision(value.configurationRevision);
  if (value.formatVersion !== 1 || value.solutionId !== solutionId) { throw new Error('Resolved theme solution identity/version does not match.'); }
  validateThemeTokens(value.tokens);
  const tokens: ThemeTokens = {};
  Object.keys(themeTokenDefaults).forEach(name => tokens[name] = value.tokens[name]);
  const canonical = { formatVersion: 1, solutionId, themeId: value.themeId,
    themeRevision: value.themeRevision, configurationRevision: value.configurationRevision, tokens };
  if (typeof value.fingerprint !== 'string' || value.fingerprint !== sha256(JSON.stringify(canonical))) {
    throw new Error('Resolved theme fingerprint does not match its tokens or identity.');
  }
}
export function validateThemeRelease(value: ThemeRelease, solutionId: string, releaseId: string): void {
  keys(value, ['formatVersion', 'solutionId', 'releaseId', 'theme'], 'theme release');
  identity(releaseId);
  if (value.formatVersion !== 1 || value.solutionId !== solutionId || value.releaseId !== releaseId) {
    throw new Error('Theme snapshot release/solution identity does not match.');
  }
  validateResolvedTheme(value.theme, solutionId);
}
export function importTheme(text: string): ThemeDefinition {
  if (typeof text !== 'string' || text.length > 16000) { throw new Error('Theme import exceeds the 16,000-character limit.'); }
  const value: ThemeDefinition = JSON.parse(text);
  validateTheme(value);
  return clone(value);
}
export function exportTheme(value: ThemeDefinition): string {
  validateTheme(value);
  return JSON.stringify(value, undefined, 2);
}

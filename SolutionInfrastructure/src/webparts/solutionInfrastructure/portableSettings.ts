import { clone, equal, ManagedColumnPolicy, ManagedColumn } from './engine';
import { ThemeCatalog, SolutionTheme, ResolvedTheme, validateThemeCatalog, validateSolutionTheme, validateResolvedTheme, resolveTheme } from './themes';
import { validateManagedColumnPolicy } from './managedColumns';
import { sha256 } from 'js-sha256';

export interface PortableSettings {
  formatVersion: number;
  themes?: ThemeCatalog;
  managedColumns?: ManagedColumnPolicy;
  solutionTheme?: SolutionTheme;
}
export interface PortableSettingsChoice { key: string; action: 'keep' | 'import'; }
export interface PortableSettingsRow {
  key: string; label: string; status: 'new' | 'same' | 'conflict' | 'blocked'; reason: string;
}
export interface PortableSettingsDestination {
  themes: ThemeCatalog; managedColumns: ManagedColumnPolicy; solutionTheme?: SolutionTheme;
}
export interface PortableSettingsPlan {
  rows: PortableSettingsRow[]; next: PortableSettingsDestination;
  changed: { themes: boolean; managedColumns: boolean; solutionTheme: boolean };
}
export const maxPortableSettingsBytes: number = 1000000;
function keys(value: Object, allowed: string[]): void {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => allowed.indexOf(key) < 0)) {
    throw new Error('Unsupported portable settings property. Only themes and managed-column definitions are portable.');
  }
}
export function validatePortableSettings(value: PortableSettings, solutionId?: string): void {
  keys(value, ['formatVersion', 'themes', 'managedColumns', 'solutionTheme']);
  if (value.formatVersion !== 1 || !value.themes && !value.managedColumns && !value.solutionTheme) {
    throw new Error('Portable settings require supported version 1 and at least one definition section.');
  }
  if (value.themes) { validateThemeCatalog(value.themes); }
  if (value.managedColumns) { validateManagedColumnPolicy(value.managedColumns); }
  if (value.solutionTheme) {
    validateSolutionTheme(value.solutionTheme, solutionId || value.solutionTheme.solutionId);
  }
  if (JSON.stringify(value).length > maxPortableSettingsBytes) { throw new Error('Portable settings exceed the size limit.'); }
}
export function exportPortableSettings(value: PortableSettings): string {
  validatePortableSettings(value); return JSON.stringify(value, undefined, 2);
}
export function importPortableSettings(text: string, solutionId?: string): PortableSettings {
  if (typeof text !== 'string' || text.length > maxPortableSettingsBytes) { throw new Error('Portable settings exceed the size limit.'); }
  const value: PortableSettings = JSON.parse(text); validatePortableSettings(value, solutionId); return clone(value);
}
export function portableSettingsFingerprint(value: Object): string { return sha256(JSON.stringify(value)); }
export function portableSolutionThemeFromSnapshot(value: ResolvedTheme, solutionId: string): SolutionTheme {
  validateResolvedTheme(value, solutionId);
  const result: SolutionTheme = { formatVersion: 1, solutionId, revision: value.configurationRevision,
    base: { formatVersion: 1, id: value.themeId, name: 'Release Theme', revision: value.themeRevision, tokens: clone(value.tokens) },
    overrides: {} };
  if (resolveTheme(result).fingerprint !== value.fingerprint) { throw new Error('Portable release theme appearance does not match the selected snapshot.'); }
  return result;
}
function nextRevision(before: number, incoming: number): number {
  const result = Math.max(before, incoming) + 1;
  if (result > 2147483646) { throw new Error('Portable settings revision limit reached. No revision was lowered.'); }
  return result;
}
function immutableColumn(before: ManagedColumn, after: ManagedColumn): boolean {
  return before.field.id === after.field.id && before.field.internalName === after.field.internalName &&
    before.field.type === after.field.type && before.source === after.source && equal(before.site, after.site);
}
export function previewPortableSettings(value: PortableSettings, destination: PortableSettingsDestination): PortableSettingsRow[] {
  validatePortableSettings(value, destination.solutionTheme && destination.solutionTheme.solutionId);
  validateThemeCatalog(destination.themes); validateManagedColumnPolicy(destination.managedColumns);
  if (destination.solutionTheme) { validateSolutionTheme(destination.solutionTheme, destination.solutionTheme.solutionId); }
  const rows: PortableSettingsRow[] = [];
  if (value.themes) {
    value.themes.themes.forEach(theme => {
      const before = destination.themes.themes.filter(candidate => candidate.id.toLowerCase() === theme.id.toLowerCase())[0];
      const blocked = before && before.id !== theme.id;
      rows.push({ key: 'theme:' + theme.id, label: theme.name,
        status: blocked ? 'blocked' : !before ? 'new' : equal(before, theme) ? 'same' : 'conflict',
        reason: blocked ? 'Saved theme identity cannot change case.' : before ? 'Keep destination or import visual tokens explicitly.' : 'Add this theme explicitly.' });
    });
    rows.push({ key: 'activeTheme', label: 'Active Global Theme', status: value.themes.activeThemeId === destination.themes.activeThemeId ? 'same' : 'conflict',
      reason: 'Importing a theme does not activate it. Choose whether to change the destination default separately.' });
  }
  if (value.managedColumns) {
    value.managedColumns.columns.forEach(column => {
      const before = destination.managedColumns.columns.filter(candidate => candidate.field.id === column.field.id)[0];
      const nameConflict = destination.managedColumns.columns.some(candidate => candidate.field.id !== column.field.id &&
        candidate.field.internalName.toLowerCase() === column.field.internalName.toLowerCase());
      const blocked = nameConflict || before && !immutableColumn(before, column);
      rows.push({ key: 'column:' + column.field.id, label: column.field.internalName,
        status: blocked ? 'blocked' : !before ? 'new' : equal(before, column) ? 'same' : 'conflict',
        reason: blocked ? 'Saved identity, internal name, type or Site Column provenance conflicts. Retire the saved entry and define a new identity.' :
          'Import definition, applicability and retirement state only. Native Site Column creation still requires reviewed Compare/Apply.' });
    });
  }
  if (value.solutionTheme) {
    rows.push({ key: 'solutionTheme', label: 'Solution Theme Baseline And Overrides',
      status: !destination.solutionTheme ? 'new' : equal(value.solutionTheme, destination.solutionTheme) ? 'same' : 'conflict',
      reason: 'Preserve the exported pinned baseline and overrides, independent of the destination global default.' });
  }
  return rows;
}
export function planPortableSettings(value: PortableSettings, destination: PortableSettingsDestination,
  choices: PortableSettingsChoice[]): PortableSettingsPlan {
  const rows = previewPortableSettings(value, destination);
  if (!Array.isArray(choices) || choices.length !== rows.length || rows.some(row =>
      choices.filter(choice => choice && choice.key === row.key && ['keep', 'import'].indexOf(choice.action) >= 0).length !== 1)) {
    throw new Error('Choose Keep Destination or Import Definition explicitly for every portable settings preview row.');
  }
  const selected = (key: string): boolean => choices.filter(choice => choice.key === key)[0].action === 'import';
  rows.forEach(row => { if (row.status === 'blocked' && selected(row.key)) { throw new Error(row.reason); } });
  const next = clone(destination);
  if (value.themes) {
    value.themes.themes.forEach(theme => {
      if (!selected('theme:' + theme.id)) { return; }
      const index = next.themes.themes.map(candidate => candidate.id).indexOf(theme.id), before = next.themes.themes[index];
      if (before && equal(before, theme)) { return; }
      const incoming = clone(theme); incoming.revision = nextRevision(before ? before.revision : 0, theme.revision);
      if (index < 0) { next.themes.themes.push(incoming); } else { next.themes.themes[index] = incoming; }
    });
    if (selected('activeTheme')) { next.themes.activeThemeId = value.themes.activeThemeId; }
    if (!equal(next.themes, destination.themes)) { next.themes.revision = nextRevision(destination.themes.revision, value.themes.revision); }
  }
  if (value.managedColumns) {
    value.managedColumns.columns.forEach(column => {
      if (!selected('column:' + column.field.id)) { return; }
      const index = next.managedColumns.columns.map(candidate => candidate.field.id).indexOf(column.field.id);
      if (index < 0) { next.managedColumns.columns.push(clone(column)); } else { next.managedColumns.columns[index] = clone(column); }
    });
    if (!equal(next.managedColumns, destination.managedColumns)) {
      next.managedColumns.revision = nextRevision(destination.managedColumns.revision, value.managedColumns.revision);
    }
  }
  if (value.solutionTheme && selected('solutionTheme') && !equal(value.solutionTheme, destination.solutionTheme)) {
    next.solutionTheme = clone(value.solutionTheme);
    next.solutionTheme.revision = nextRevision(destination.solutionTheme ? destination.solutionTheme.revision : 0, value.solutionTheme.revision);
  }
  validateThemeCatalog(next.themes); validateManagedColumnPolicy(next.managedColumns);
  if (next.solutionTheme) { validateSolutionTheme(next.solutionTheme, next.solutionTheme.solutionId); }
  return { rows, next, changed: { themes: !equal(next.themes, destination.themes),
    managedColumns: !equal(next.managedColumns, destination.managedColumns), solutionTheme: !equal(next.solutionTheme, destination.solutionTheme) } };
}

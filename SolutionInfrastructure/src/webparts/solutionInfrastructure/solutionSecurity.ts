import { SolutionDefinition } from './engine';

export type SolutionPermission = 'Read' | 'ContributeNoDelete' | 'Contribute' | 'FullControl';
export interface SolutionSecurityGroup { id: string; name: string; description: string; }
export interface SolutionSecurityGrant { groupId: string; permission: SolutionPermission; }
export interface SolutionSecurityProfile {
  id: string; name: string; mode: 'lockdown' | 'additive' | 'managed'; grants: SolutionSecurityGrant[];
}
export interface SolutionSecurityOverride { kind: 'resource' | 'page'; objectId: string; profileId: string; }
export interface SolutionPrivateFolder {
  id: string; resourceId: string; name: string;
  ownerPermission: 'Read' | 'ContributeNoDelete' | 'Contribute';
  reviewerGroupIds: string[]; reviewerPermission: 'Read' | 'ContributeNoDelete' | 'Contribute';
}
export interface SolutionSecurityDefinition {
  folders?: SolutionPrivateFolder[];
  groups: SolutionSecurityGroup[]; profiles: SolutionSecurityProfile[]; defaultProfileId: string;
  overrides: SolutionSecurityOverride[];
}
export const solutionPermissions: SolutionPermission[] = ['Read', 'ContributeNoDelete', 'Contribute', 'FullControl'];
export function requiresSolutionSecurity(solution: SolutionDefinition): boolean {
  return !!solution.security || solution.resources.some(resource => resource.itemPrivacy !== undefined);
}

function keys(value: Object, allowed: string[], label: string): void {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => allowed.indexOf(key) < 0)) {
    throw new Error(label + ' contains unsupported fields. Membership, owners and destination IDs are not portable.');
  }
}
function text(value: string, label: string, maximum: number, required: boolean = true): void {
  if (typeof value !== 'string' || value.length > maximum || required && !value.trim() || /[\x00-\x1f]/.test(value)) {
    throw new Error('Invalid ' + label + '.');
  }
}
function unique(values: string[], label: string): void {
  if (values.some((value, index) => values.slice(0, index).indexOf(value.toLowerCase()) >= 0)) {
    throw new Error('Duplicate ' + label + '.');
  }
}
function id(value: string): void {
  if (typeof value !== 'string' || !/^[a-zA-Z0-9][a-zA-Z0-9_-]{0,63}$/.test(value)) { throw new Error('Invalid security logical ID.'); }
}
export function validateSolutionSecurity(solution: SolutionDefinition): void {
  const security = solution.security;
  if (security === undefined) { return; }
  keys(security, ['groups', 'profiles', 'defaultProfileId', 'overrides', 'folders'], 'Solution security');
  if (!Array.isArray(security.groups) || security.groups.length > 50 ||
      !Array.isArray(security.profiles) || security.profiles.length > 50 ||
      !Array.isArray(security.overrides) || security.overrides.length > 150) { throw new Error('Security supports 50 groups, 50 profiles and 150 overrides.'); }
  if (security.folders !== undefined) {
    if (!Array.isArray(security.folders) || security.folders.length > 100) { throw new Error('Security supports at most 100 explicit private folders.'); }
    security.folders.forEach(folder => {
      keys(folder, ['id', 'resourceId', 'name', 'ownerPermission', 'reviewerGroupIds', 'reviewerPermission'], 'Private folder'); id(folder.id);
      text(folder.name, 'private folder name', 128);
      if (folder.name !== folder.name.trim() || /[\\/:*?"<>|#%'\x7f]/.test(folder.name) ||
          folder.name === '.' || folder.name === '..' || /[. ]$/.test(folder.name) ||
          !solution.resources.some(resource => resource.id === folder.resourceId && resource.kind === 'library')) {
        throw new Error('Private folders require a defined library and a safe single folder segment.');
      }
      if (['Read', 'ContributeNoDelete', 'Contribute'].indexOf(folder.ownerPermission) < 0 ||
          ['Read', 'ContributeNoDelete', 'Contribute'].indexOf(folder.reviewerPermission) < 0 ||
          !Array.isArray(folder.reviewerGroupIds) || folder.reviewerGroupIds.length > 50 ||
          folder.reviewerGroupIds.some(groupId => !security.groups.some(group => group.id === groupId))) {
        throw new Error('Private folder permissions require explicit supported owner permissions and defined reviewer groups.');
      }
      unique(folder.reviewerGroupIds, 'private folder reviewer');
    });
    unique(security.folders.map(folder => folder.id), 'private folder ID');
    unique(security.folders.map(folder => folder.resourceId + ':' + folder.name), 'private folder path');
  }
  security.groups.forEach(group => {
    keys(group, ['id', 'name', 'description'], 'Security group'); id(group.id);
    text(group.name, 'security group name', 100); text(group.description, 'security group description', 1000, false);
    if (group.name !== group.name.trim() || /[\\/:*?"<>|]/.test(group.name)) { throw new Error('Use a trimmed, safe security group name.'); }
  });
  unique(security.groups.map(group => group.id.toLowerCase()), 'security group ID');
  unique(security.groups.map(group => group.name.toLowerCase()), 'security group name');
  security.profiles.forEach(profile => {
    keys(profile, ['id', 'name', 'mode', 'grants'], 'Security profile'); id(profile.id); text(profile.name, 'security profile name', 100);
    if (['lockdown', 'additive', 'managed'].indexOf(profile.mode) < 0 || !Array.isArray(profile.grants) || !profile.grants.length || profile.grants.length > 50) {
      throw new Error('A security profile requires a reviewed mode and 1 to 50 group grants.');
    }
    profile.grants.forEach(grant => {
      keys(grant, ['groupId', 'permission'], 'Security grant');
      if (!security.groups.some(group => group.id === grant.groupId) || solutionPermissions.indexOf(grant.permission) < 0) {
        throw new Error('Security grants must reference a defined group and supported permission.');
      }
    });
    unique(profile.grants.map(grant => grant.groupId.toLowerCase()), 'profile group grant');
  });
  unique(security.profiles.map(profile => profile.id.toLowerCase()), 'security profile ID');
  unique(security.profiles.map(profile => profile.name.toLowerCase()), 'security profile name');
  if (typeof security.defaultProfileId !== 'string' || security.defaultProfileId &&
      !security.profiles.some(profile => profile.id === security.defaultProfileId)) { throw new Error('Select a defined default security profile or no default.'); }
  security.overrides.forEach(override => {
    keys(override, ['kind', 'objectId', 'profileId'], 'Security override');
    if (['resource', 'page'].indexOf(override.kind) < 0 ||
        !(override.kind === 'resource' ? solution.resources.some(object => object.id === override.objectId) :
          solution.pages.some(object => object.id === override.objectId)) ||
        !security.profiles.some(profile => profile.id === override.profileId)) { throw new Error('Security overrides require a registered scope and defined profile.'); }
  });
  unique(security.overrides.map(override => override.kind + ':' + override.objectId.toLowerCase()), 'security scope override');
}
export function securityGroupName(solution: SolutionDefinition, group: SolutionSecurityGroup): string {
  return solution.abbreviation + ' ' + group.name;
}
export function scopeSecurityProfile(solution: SolutionDefinition, kind: 'resource' | 'page', objectId: string): SolutionSecurityProfile {
  if (!solution.security) { return undefined; }
  const override = solution.security.overrides.filter(value => value.kind === kind && value.objectId === objectId)[0];
  const profileId = override ? override.profileId : solution.security.defaultProfileId;
  return solution.security.profiles.filter(profile => profile.id === profileId)[0];
}

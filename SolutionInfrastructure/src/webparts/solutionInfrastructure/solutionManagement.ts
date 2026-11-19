import { ManagementMetadata, SolutionDefinition } from './engine';

export type ManagementStatus = 'Managed' | 'Unmanaged' | 'Mixed' | 'Unclassified';
export interface ManagementSubject { management?: ManagementMetadata; }

/** Saved intent/adoption only; never infers compliance, ownership or authority from observations. */
export function managementStatus(value: ManagementSubject): ManagementStatus {
  const metadata = value && value.management;
  if (!metadata || typeof metadata !== 'object' || Array.isArray(metadata) ||
      Object.keys(metadata).length !== 1 || !Object.prototype.hasOwnProperty.call(metadata, 'intent')) { return 'Unclassified'; }
  return metadata.intent === 'managed' ? 'Managed' : metadata.intent === 'unmanaged' ? 'Unmanaged' : 'Unclassified';
}

export function classifySolutionManagement(solution: SolutionDefinition): ManagementStatus {
  const states = [managementStatus(solution)].concat(solution.resources.map(managementStatus), solution.pages.map(managementStatus));
  if (states.indexOf('Managed') >= 0 && states.indexOf('Unmanaged') >= 0) { return 'Mixed'; }
  if (states.indexOf('Unclassified') >= 0) { return 'Unclassified'; }
  return states[0];
}

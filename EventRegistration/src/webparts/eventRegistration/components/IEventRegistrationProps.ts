import { SPHttpClient } from '@microsoft/sp-http';
import { IRegistrationSelection } from '../models';

export interface IEventRegistrationProps {
  title: string;
  description: string;
  displayMode?: string;
  registrationPageUrl?: string;
  webUrl: string;
  instanceId: string;
  spHttpClient: SPHttpClient;
  listPrefix: string;
  organizerGroupId: number;
  ownerGroupId?: number;
  singularTerm?: string;
  pluralTerm?: string;
  childSingularTerm?: string;
  childPluralTerm?: string;
  onListsInitialized?: () => void;
  buttonDisplayMode: string;
  enableDiagnostics: boolean;
  initialEventId: number;
  initialSessionId: number;
  sourceUrl: string;
  onRegistrationSelected: (selection: IRegistrationSelection) => void;
}

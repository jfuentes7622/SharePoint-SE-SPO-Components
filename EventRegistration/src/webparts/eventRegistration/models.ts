export interface IUserInfo {
  id: number;
  title: string;
  email: string;
  loginName?: string;
}

export type EventLocationType = 'Physical' | 'Online' | 'Hybrid' | 'To Be Determined';

export interface IEventItem {
  Id: number;
  Title: string;
  ERDescription?: string;
  ERLocation?: string;
  ERLocationType?: EventLocationType;
  EROrganizerId?: number;
  EROrganizer?: IUserInfo;
  ERStatus: string;
  ERRegistrationMode: string;
  ERRecurrenceType: string;
  ERRecurrenceInterval: number;
  ERRecurrenceDays?: string;
  ERRecurrenceUntil?: string;
  ERRegistrationOpen?: string;
  ERRegistrationClose?: string;
  ERMaxSeatsPerRegistration: number;
  ERTiming?: 'scheduled' | 'anytime';
  EREnrollment?: 'open' | 'assigned';
  ERTrainingEnabled?: boolean;
  ERCompleteBy?: string;
  ERPlanParentId?: number;
  ERGenerationKey?: string;
  ERPlanSnapshot?: string;
  ERTimezone?: string;
  ERAllowUnregister?: boolean;
  ERActionIntents?: string;
}

export interface ISessionItem {
  Id: number;
  Title: string;
  EREventId: number;
  ERStart: string;
  EREnd: string;
  ERCapacity: number;
  ERWaitlistCapacity: number;
  ERStatus: string;
  EROccurrenceKey: string;
}

export interface ISlotItem {
  Id: number;
  EREventId: number;
  ERSessionId: number;
  ERSlotNumber: number;
  ERStatus: string;
  ERClaimedById?: number;
  ERRegistrationId?: number;
  ERAttendeeId?: number;
  ERAttendeeKey?: string;
  etag?: string;
}

export interface IRegistrationItem {
  Id: number;
  EREventId: number;
  EREvent?: { Title?: string };
  ERSessionId?: number;
  ERRegistrantId: number;
  ERRegistrant?: IUserInfo;
  ERScope: string;
  ERSeatCount: number;
  ERStatus: string;
  ERConfirmationNumber: string;
  ERCreatedAt: string;
}

export interface IAttendeeItem {
  Id: number;
  ERRegistrationId: number;
  EREventId: number;
  ERSessionId?: number;
  ERAttendeeId: number;
  ERAttendee?: IUserInfo;
  ERAttendeeKey: string;
  ERStatus: string;
  ERSlotId?: number;
}

export interface IRegistrationOverview {
  registrations: IRegistrationItem[];
  attendees: IAttendeeItem[];
  sessions: ISessionItem[];
}

export interface IRegistrationRequest {
  event: IEventItem;
  session?: ISessionItem;
  sessions: ISessionItem[];
  registrant: IUserInfo;
  attendees: IUserInfo[];
  scope: string;
  waitlistOnly?: boolean;
  notificationEmail?: string;
}

export interface IAvailability {
  sessionId: number;
  capacity: number;
  claimed: number;
  available: number;
  waitlistCapacity: number;
  waitlisted: number;
}

export interface ISetupResult {
  createdLists: string[];
  createdFields: string[];
  validatedLists: string[];
  errors: string[];
}

export interface IEventDraft {
  id?: number;
  title: string;
  description: string;
  location: string;
  locationType?: EventLocationType;
  organizerId: number;
  status: string;
  registrationMode: string;
  recurrenceType: string;
  recurrenceInterval: number;
  recurrenceDays: string[];
  recurrenceUntil: string;
  registrationOpen: string;
  registrationClose: string;
  maxSeatsPerRegistration: number;
  firstStart: string;
  firstEnd: string;
  capacity: number;
  waitlistCapacity: number;
  timing?: 'scheduled' | 'anytime';
  enrollment?: 'open' | 'assigned';
  trainingEnabled?: boolean;
  completeBy?: string;
  planParentId?: number;
  generationKey?: string;
  planSnapshot?: string;
  timezone?: string;
  allowUnregister?: boolean;
}

export interface IAttendeePolicy {
  id: number;
  mode: 'open' | 'restricted';
  etag: string;
}

export interface IEligibleAttendee {
  Id: number;
  ERPersonId: number;
  ERPerson?: { Id: number; Title: string; EMail?: string; LoginName?: string };
  ERActive: boolean;
  etag?: string;
}

export type TrainingStatus = 'notStarted' | 'inProgress' | 'submitted' | 'completed' | 'withdrawn' | 'waived';

export interface ITrainingAssignment {
  Id: number;
  EREventId: number;
  EREvent?: { Title: string; ERCompleteBy?: string; ERTiming?: string; EROrganizerId?: number };
  ERPersonId: number;
  ERPerson?: { Title: string; EMail?: string };
  ERRequired: boolean;
  ERProgress: TrainingStatus;
  ERCompletedOn?: string;
  ERConfirmedOn?: string;
  ERConfirmedById?: number;
  ERNotes?: string;
  EREvidenceUrl?: string;
  ERHistory?: string;
  etag?: string;
}

export interface IRegistrationResult {
  registration: IRegistrationItem;
  attendees: IAttendeeItem[];
  status: string;
}

export interface IRegistrationSelection {
  id: number;
  status: string;
  confirmation: string;
}

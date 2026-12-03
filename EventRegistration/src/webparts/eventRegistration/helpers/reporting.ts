import { ITrainingAssignment, IRegistrationItem, IAttendeeItem, ISessionItem } from '../models';

export interface ICompletionSummary {
  total: number;
  applicable: number;
  completed: number;
  waived: number;
  withdrawn: number;
  percent?: number;
}

export interface IReportFilter {
  eventId: number;
  from: string;
  to: string;
  trainingStatus: string;
  registrationStatus: string;
}

export interface IReportData {
  assignments: ITrainingAssignment[];
  registrations: IRegistrationItem[];
  attendees: IAttendeeItem[];
  sessions: ISessionItem[];
}

export function assignmentFinal(row: ITrainingAssignment): boolean {
  return ['completed', 'waived', 'withdrawn'].indexOf(row.ERProgress) >= 0;
}

export function assignmentOverdue(row: ITrainingAssignment, now: number = Date.now()): boolean {
  return !assignmentFinal(row) && !!row.EREvent && !!row.EREvent.ERCompleteBy
    && new Date(row.EREvent.ERCompleteBy).getTime() < now;
}

export function completionSummary(rows: ITrainingAssignment[]): ICompletionSummary {
  var waived = rows.filter((row): boolean => row.ERProgress === 'waived').length;
  var withdrawn = rows.filter((row): boolean => row.ERProgress === 'withdrawn').length;
  var applicable = rows.length - waived - withdrawn;
  var completed = rows.filter((row): boolean => row.ERProgress === 'completed').length;
  return { total: rows.length, applicable, completed, waived, withdrawn,
    percent: applicable ? Math.round(completed / applicable * 1000) / 10 : undefined };
}

export function registrationHistory(registration: IRegistrationItem, attendees: IAttendeeItem[], sessions: ISessionItem[],
  userId: number, now: number = Date.now()): boolean {
  if (registration.ERStatus === 'cancelled') { return true; }
  var rows = attendees.filter((row): boolean => row.ERRegistrationId === registration.Id
    && (registration.ERRegistrantId === userId || row.ERAttendeeId === userId));
  if (rows.length && rows.every((row): boolean => row.ERStatus === 'cancelled')) { return true; }
  var ids: number[] = rows.filter((row): boolean => row.ERStatus !== 'cancelled')
    .map((row): number => row.ERSessionId).filter((id): boolean => !!id);
  if (!ids.length && registration.ERSessionId) { ids.push(registration.ERSessionId); }
  return ids.length > 0 && ids.every((id): boolean => {
    var session = sessions.filter((row): boolean => row.Id === id)[0];
    return !!session && (session.ERStatus === 'cancelled' || new Date(session.EREnd).getTime() < now);
  });
}

export function reportDateError(filter: IReportFilter): string {
  if ([filter.from, filter.to].some((value): boolean => !!value
    && (!/^\d{4}-\d{2}-\d{2}$/.test(value) || !isFinite(new Date(value + 'T00:00:00').getTime())))) {
    return 'Enter valid report dates.';
  }
  return filter.from && filter.to && filter.from > filter.to ? 'From Date must not be after To Date.' : '';
}

export function filterReport(assignments: ITrainingAssignment[], registrations: IRegistrationItem[],
  attendees: IAttendeeItem[], sessions: ISessionItem[], filter: IReportFilter): IReportData {
  var error = reportDateError(filter);
  if (error) { throw new Error(error); }
  var from = filter.from ? new Date(filter.from + 'T00:00:00').getTime() : -Infinity;
  var to = filter.to ? new Date(filter.to + 'T23:59:59.999').getTime() : Infinity;
  function dateMatches(value?: string): boolean {
    if (!filter.from && !filter.to) { return true; }
    var date = value ? new Date(value).getTime() : NaN;
    return isFinite(date) && date >= from && date <= to;
  }
  function eventMatches(id: number): boolean { return !filter.eventId || id === filter.eventId; }
  var training = assignments.filter((row): boolean => eventMatches(row.EREventId)
    && dateMatches(row.EREvent && row.EREvent.ERCompleteBy)
    && (filter.trainingStatus === 'all' || (filter.trainingStatus === 'overdue' ? assignmentOverdue(row) : row.ERProgress === filter.trainingStatus)));
  var bookings = registrations.filter((row): boolean => eventMatches(row.EREventId) && dateMatches(row.ERCreatedAt)
    && (filter.registrationStatus === 'all' || row.ERStatus === filter.registrationStatus));
  var occurrences = sessions.filter((row): boolean => eventMatches(row.EREventId) && dateMatches(row.ERStart));
  return { assignments: training, registrations: bookings, sessions: occurrences,
    attendees: attendees.filter((row): boolean => bookings.some((booking): boolean => booking.Id === row.ERRegistrationId)
      && occurrences.some((session): boolean => session.Id === row.ERSessionId)) };
}

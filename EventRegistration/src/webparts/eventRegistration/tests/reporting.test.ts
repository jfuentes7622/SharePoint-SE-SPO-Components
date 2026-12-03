import { assert } from 'chai';
import { completionSummary, assignmentOverdue, registrationHistory, filterReport, IReportFilter } from '../helpers/reporting';
import { ITrainingAssignment, IRegistrationItem, IAttendeeItem, ISessionItem } from '../models';

describe('Event Registration history and reporting', function(): void {
  function training(status: string, required: boolean = true, deadline?: string): ITrainingAssignment {
    return { Id: 1, EREventId: 10, ERPersonId: 1, ERRequired: required,
      ERProgress: status, EREvent: { Title: 'Training', ERCompleteBy: deadline } } as ITrainingAssignment;
  }

  it('counts only confirmed completions, excludes waived/withdrawn and uses N/A for no applicable work', function(): void {
    var rows = [training('completed'), training('submitted'), training('inProgress'), training('waived'), training('withdrawn')];
    assert.deepEqual(completionSummary(rows), { total: 5, applicable: 3, completed: 1, waived: 1, withdrawn: 1, percent: 33.3 });
    assert.isUndefined(completionSummary([]).percent);
    assert.isUndefined(completionSummary([training('waived'), training('withdrawn')]).percent);
    assert.equal(completionSummary([training('completed'), training('completed', false)]).percent, 100);
    assert.isTrue(assignmentOverdue(training('submitted', true, '2020-01-01'), new Date('2026-01-01').getTime()));
    assert.isFalse(assignmentOverdue(training('completed', true, '2020-01-01'), new Date('2026-01-01').getTime()));
  });

  it('keeps ongoing series current and classifies past or personally cancelled attendance as history', function(): void {
    var booking = { Id: 2, ERRegistrantId: 9, ERStatus: 'confirmed' } as IRegistrationItem;
    var rows = [
      { ERRegistrationId: 2, ERAttendeeId: 1, ERSessionId: 20, ERStatus: 'confirmed' },
      { ERRegistrationId: 2, ERAttendeeId: 1, ERSessionId: 21, ERStatus: 'confirmed' },
      { ERRegistrationId: 2, ERAttendeeId: 8, ERSessionId: 22, ERStatus: 'confirmed' }
    ] as IAttendeeItem[];
    var sessions = [{ Id: 20, EREnd: '2020-01-01' }, { Id: 21, EREnd: '2030-01-01' }, { Id: 22, EREnd: '2040-01-01' }] as ISessionItem[];
    var now = new Date('2026-01-01').getTime();
    assert.isFalse(registrationHistory(booking, rows, sessions, 1, now));
    sessions[1].EREnd = '2021-01-01';
    assert.isTrue(registrationHistory(booking, rows, sessions, 1, now), 'Another attendee future session must not hide personal history');
    rows[0].ERStatus = rows[1].ERStatus = 'cancelled';
    sessions[1].EREnd = '2030-01-01';
    assert.isTrue(registrationHistory(booking, rows, sessions, 1, now));
    assert.isFalse(registrationHistory(booking, [], [], 1, now), 'Unknown dates do not prove a booking is past');
    booking.ERStatus = 'cancelled';
    assert.isTrue(registrationHistory(booking, [], [], 1, now));
  });

  it('applies inclusive local date, event and separate status filters without double-counting series bookings', function(): void {
    var filter: IReportFilter = { eventId: 10, from: '2026-05-01', to: '2026-05-31',
      trainingStatus: 'submitted', registrationStatus: 'confirmed' };
    var assignments = [training('submitted', true, new Date(2026, 4, 31, 23, 59, 59).toISOString()),
      training('completed', true, '2026-05-10'), training('submitted')];
    var bookings = [
      { Id: 2, EREventId: 10, ERCreatedAt: new Date(2026, 4, 1).toISOString(), ERStatus: 'confirmed', ERScope: 'series' },
      { Id: 3, EREventId: 10, ERCreatedAt: '2026-05-10', ERStatus: 'cancelled' },
      { Id: 4, EREventId: 11, ERCreatedAt: '2026-05-10', ERStatus: 'confirmed' }
    ] as IRegistrationItem[];
    var sessions = [{ Id: 20, EREventId: 10, ERStart: '2026-05-10' },
      { Id: 21, EREventId: 10, ERStart: '2026-05-15' }, { Id: 22, EREventId: 10, ERStart: '2026-06-15' }] as ISessionItem[];
    var attendees = [20, 21, 22].map((id, index): IAttendeeItem =>
      ({ Id: index + 1, ERRegistrationId: 2, ERSessionId: id, ERAttendeeId: 1 } as IAttendeeItem));
    var report = filterReport(assignments, bookings, attendees, sessions, filter);
    assert.lengthOf(report.assignments, 1);
    assert.lengthOf(report.registrations, 1);
    assert.lengthOf(report.attendees, 2);
    assert.lengthOf(report.sessions, 2);
    filter.from = '2026-06-01';
    assert.throws(function(): void { filterReport(assignments, bookings, attendees, sessions, filter); }, 'From Date');
  });
});

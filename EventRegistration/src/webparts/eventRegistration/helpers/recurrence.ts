import { planningLocal, planningInstant, IPlanningSettings } from './planning';
import { IEventDraft } from '../models';

export interface IRecurrenceSettings {
  type: string;
  interval: number;
  weekdays: number[];
  until: Date;
  timezone?: string;
}

export interface IOccurrence {
  start: Date;
  end: Date;
  key: string;
}

export function eventOccurrences(draft: IEventDraft, eventId: number = 0): IOccurrence[] {
  if (draft.timing === 'anytime') { return []; }
  if (draft.recurrenceType !== 'none' && !draft.recurrenceUntil) {
    throw new Error('A recurrence-until date is required for repeating events.');
  }
  return generateOccurrences(eventId, new Date(draft.firstStart), new Date(draft.firstEnd), {
    type: draft.recurrenceType,
    interval: draft.recurrenceInterval,
    weekdays: (draft.recurrenceDays || []).map(function(day: string): number { return Number(day); }),
    until: draft.recurrenceUntil ? new Date(draft.recurrenceUntil) : new Date(draft.firstStart),
    timezone: draft.timezone
  });
}

export function eventCalendarWarnings(occurrences: IOccurrence[], settings: IPlanningSettings, zone: string): string[] {
  var warnings: string[] = [];
  var reviewed: { [date: string]: boolean } = Object.create(null);
  var weekdays = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
  occurrences.forEach(function(occurrence: IOccurrence): void {
    var first = planningLocal(occurrence.start, zone).slice(0, 10);
    // End times are exclusive: ending at midnight does not occupy the following day.
    var last = planningLocal(new Date(occurrence.end.getTime() - 1), zone).slice(0, 10);
    var cursor = new Date(first + 'T00:00:00Z');
    while (cursor.toISOString().slice(0, 10) <= last) {
      var date = cursor.toISOString().slice(0, 10);
      if (!reviewed[date]) {
        reviewed[date] = true;
        if (settings.weekdays.indexOf(cursor.getUTCDay()) < 0) {
          warnings.push(date + ' (' + weekdays[cursor.getUTCDay()] + ') is a non-working day.');
        }
        settings.exclusions.filter(function(item): boolean { return item.date === date; }).forEach(function(item): void {
          warnings.push(date + ' is excluded: ' + item.title + '.');
        });
      }
      cursor.setUTCDate(cursor.getUTCDate() + 1);
    }
  });
  return warnings;
}

function pad(value: number): string {
  return value < 10 ? '0' + String(value) : String(value);
}

export function occurrenceKey(eventId: number, start: Date): string {
  return String(eventId) + '-'
    + String(start.getUTCFullYear()) + pad(start.getUTCMonth() + 1) + pad(start.getUTCDate())
    + 'T' + pad(start.getUTCHours()) + pad(start.getUTCMinutes()) + pad(start.getUTCSeconds()) + 'Z';
}

export function normalizeWeekdays(values: number[]): number[] {
  var found: { [key: string]: boolean } = {};
  var result: number[] = [];
  (values || []).forEach(function(value: number): void {
    if (value >= 0 && value <= 6 && !found[String(value)]) {
      found[String(value)] = true;
      result.push(value);
    }
  });
  return result.sort(function(a: number, b: number): number { return a - b; });
}

function sameOrBefore(left: Date, right: Date): boolean {
  return left.getTime() <= right.getTime();
}

export function generateOccurrences(
  eventId: number,
  firstStart: Date,
  firstEnd: Date,
  settings: IRecurrenceSettings,
  maximum?: number
): IOccurrence[] {
  if (!firstStart || !firstEnd || isNaN(firstStart.getTime()) || isNaN(firstEnd.getTime())) {
    throw new Error('Start and end must be valid dates.');
  }
  if (firstEnd.getTime() <= firstStart.getTime()) {
    throw new Error('Session end must be after its start.');
  }
  var limit = maximum && maximum > 0 ? maximum : 366;
  var interval = settings.interval > 0 ? Math.floor(settings.interval) : 1;
  var until = settings.until && !isNaN(settings.until.getTime()) ? settings.until : firstStart;
  var duration = firstEnd.getTime() - firstStart.getTime();
  var type = String(settings.type || 'none').toLowerCase();
  var occurrences: IOccurrence[] = [];

  if (type === 'none') {
    return [{ start: firstStart, end: firstEnd, key: occurrenceKey(eventId, firstStart) }];
  }

  if (settings.timezone) {
    if (type !== 'daily' && type !== 'weekly') { throw new Error('Recurrence type must be none, daily, or weekly.'); }
    var zone = settings.timezone;
    var wallStart = new Date(planningLocal(firstStart, zone) + ':00Z');
    var wallUntil = new Date(planningLocal(until, zone) + ':00Z');
    var wall = new Date(wallStart.getTime());
    var days = normalizeWeekdays(settings.weekdays || []);
    if (!days.length) { days = [wallStart.getUTCDay()]; }
    while (sameOrBefore(wall, wallUntil) && occurrences.length < limit) {
      var index = Math.floor((wall.getTime() - wallStart.getTime()) / 86400000);
      if (type === 'daily' || Math.floor(index / 7) % interval === 0 && days.indexOf(wall.getUTCDay()) >= 0) {
        var actual = new Date(planningInstant(wall.toISOString().slice(0, 16), zone));
        if (sameOrBefore(actual, until)) {
          occurrences.push({ start: actual, end: new Date(actual.getTime() + duration), key: occurrenceKey(eventId, actual) });
        }
      }
      wall.setUTCDate(wall.getUTCDate() + (type === 'daily' ? interval : 1));
    }
    return occurrences;
  }

  if (type === 'daily') {
    var daily = new Date(firstStart.getTime());
    while (sameOrBefore(daily, until) && occurrences.length < limit) {
      occurrences.push({
        start: new Date(daily.getTime()),
        end: new Date(daily.getTime() + duration),
        key: occurrenceKey(eventId, daily)
      });
      daily.setDate(daily.getDate() + interval);
    }
    return occurrences;
  }

  if (type !== 'weekly') {
    throw new Error('Recurrence type must be none, daily, or weekly.');
  }
  var weekdays = normalizeWeekdays(settings.weekdays || []);
  if (weekdays.length === 0) {
    weekdays = [firstStart.getDay()];
  }
  var cursor = new Date(firstStart.getTime());
  cursor.setHours(firstStart.getHours(), firstStart.getMinutes(), firstStart.getSeconds(), firstStart.getMilliseconds());
  while (sameOrBefore(cursor, until) && occurrences.length < limit) {
    var elapsedDays = Math.floor((cursor.getTime() - firstStart.getTime()) / 86400000);
    var weekIndex = Math.floor(elapsedDays / 7);
    if (weekIndex % interval === 0 && weekdays.indexOf(cursor.getDay()) >= 0) {
      occurrences.push({
        start: new Date(cursor.getTime()),
        end: new Date(cursor.getTime() + duration),
        key: occurrenceKey(eventId, cursor)
      });
    }
    cursor.setDate(cursor.getDate() + 1);
  }
  return occurrences;
}

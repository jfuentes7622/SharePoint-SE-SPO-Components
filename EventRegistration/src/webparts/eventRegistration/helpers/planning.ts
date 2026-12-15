export interface IPlanningBreak { title: string; start: string; end: string; }
export interface IPlanningExclusion { date: string; title: string; }
export interface IPlanningSettings {
  timezone: string;
  start: string;
  end: string;
  hoursPerDay: number;
  weekdays: number[];
  breaks: IPlanningBreak[];
  exclusions: IPlanningExclusion[];
  holidayYears: number[];
}
export interface IPlanSubject {
  key: string;
  title: string;
  order: number;
  days: number;
  hours: number;
  minutes: number;
  location: string;
}
export interface IEventPlan {
  key: string;
  title: string;
  revision: number;
  capacity: number;
  waitlistCapacity: number;
  exposed: boolean;
  allowUnregister: boolean;
  subjects: IPlanSubject[];
}
export interface IScheduledSubject {
  key: string;
  title: string;
  minutes: number;
  segments: { start: string; end: string }[];
}
export interface IPlanningDecision {
  continuation: 'stop' | 'continue' | 'overtime';
  includeNonWorkingDays: boolean;
  includeExcludedDates: boolean;
  startOverrides?: { [key: string]: string };
}
export interface ISchedulePreview {
  timezone: string;
  subjects: IScheduledSubject[];
  warnings: string[];
  blocked: boolean;
}

export function defaultPlanningSettings(): IPlanningSettings {
  return { timezone: '', start: '08:00', end: '17:00', hoursPerDay: 8, weekdays: [1, 2, 3, 4, 5],
    breaks: [{ title: 'Lunch', start: '12:00', end: '13:00' }], exclusions: [], holidayYears: [] };
}

export function resolvePlanningTimezone(configured: string, browser?: string): string {
  var zone = String(configured || '').trim() || browser;
  if (!zone) { throw new Error('No timezone configured. Set Timezone in Global Settings or enable browser timezone detection.'); }
  try {
    return new Intl.DateTimeFormat('en-US', { timeZone: zone }).resolvedOptions().timeZone;
  } catch (error) {
    throw new Error('Invalid timezone "' + zone + '". Correct Global Settings before creating an event.');
  }
}

export function browserPlanningTimezone(): string {
  return Intl.DateTimeFormat().resolvedOptions().timeZone;
}

function pad(value: number): string { return value < 10 ? '0' + value : String(value); }
export function clockMinutes(clock: string): number {
  if (!/^(?:[01][0-9]|2[0-3]):[0-5][0-9]$/.test(clock)) { throw new Error('Use a valid HH:mm time.'); }
  return Number(clock.slice(0, 2)) * 60 + Number(clock.slice(3));
}
export function planningLocal(instant: Date, zone: string): string {
  var date = new Intl.DateTimeFormat('en-US', { timeZone: zone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(instant).split('/');
  var clock = new Intl.DateTimeFormat('en-GB', { timeZone: zone, hour: '2-digit', minute: '2-digit', hour12: false }).format(instant);
  return date[2] + '-' + date[0] + '-' + date[1] + 'T' + clock.replace(/^24:/, '00:');
}
function validDate(date: string): boolean {
  return /^\d{4}-\d{2}-\d{2}$/.test(date) && isFinite(Date.parse(date + 'T00:00:00Z'))
    && new Date(date + 'T00:00:00Z').toISOString().slice(0, 10) === date;
}

// Find all matching offsets, including both sides of a clock change, rather than choosing an ambiguous time.
export function planningInstant(local: string, zone: string): string {
  if (!/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(local) || !validDate(local.slice(0, 10))) {
    throw new Error('Enter a valid local date and time.');
  }
  clockMinutes(local.slice(11));
  var wall = Date.parse(local + ':00Z');
  var offsets: number[] = [];
  [-36, 0, 36].forEach(function(hours: number): void {
    var probe = new Date(wall + hours * 3600000);
    var offset = Date.parse(planningLocal(probe, zone) + ':00Z') - probe.getTime();
    if (offsets.indexOf(offset) < 0) { offsets.push(offset); }
  });
  var matches = offsets.map(function(offset: number): Date { return new Date(wall - offset); })
    .filter(function(candidate: Date): boolean { return planningLocal(candidate, zone) === local; });
  if (matches.length !== 1) {
    throw new Error('The local time ' + local + ' is ' + (matches.length ? 'ambiguous' : 'nonexistent')
      + ' because of a timezone clock change. Choose another time.');
  }
  return matches[0].toISOString();
}

export function validatePlanningSettings(settings: IPlanningSettings): void {
  var start = clockMinutes(settings.start);
  var end = clockMinutes(settings.end);
  if (end <= start || !isFinite(settings.hoursPerDay) || settings.hoursPerDay <= 0 || settings.hoursPerDay > 24) {
    throw new Error('Set a positive working day and valid daily start/end times.');
  }
  if (!settings.weekdays.length || settings.weekdays.some(function(day: number): boolean {
    return day < 0 || day > 6 || Math.floor(day) !== day;
  })) { throw new Error('Select at least one valid working weekday.'); }
  var ranges = settings.breaks.map(function(item: IPlanningBreak): number[] {
    var a = clockMinutes(item.start); var b = clockMinutes(item.end);
    if (!item.title.trim() || a < start || b > end || a >= b) { throw new Error('Each named break must fit inside the working day.'); }
    return [a, b];
  }).sort(function(a: number[], b: number[]): number { return a[0] - b[0]; });
  var minutes = end - start;
  ranges.forEach(function(range: number[], index: number): void {
    if (index && range[0] < ranges[index - 1][1]) { throw new Error('Lunch and break times cannot overlap.'); }
    minutes -= range[1] - range[0];
  });
  if (Math.abs(minutes - settings.hoursPerDay * 60) > 0.001) {
    throw new Error('Hours Per Day must equal the daily window minus lunch and breaks (' + minutes / 60 + ' hours).');
  }
  var dates: string[] = [];
  settings.exclusions.forEach(function(item: IPlanningExclusion): void {
    if (!validDate(item.date) || !item.title.trim() || dates.indexOf(item.date) >= 0) {
      throw new Error('Excluded dates must be valid, named and unique.');
    }
    dates.push(item.date);
  });
  if (settings.timezone.trim()) { resolvePlanningTimezone(settings.timezone); }
}

export function validateEventPlan(plan: IEventPlan, settings: IPlanningSettings): void {
  if (!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,99}$/.test(plan.key) || !plan.title.trim()) {
    throw new Error('A stable Plan Key (letters, digits, dot, dash or underscore) and title are required.');
  }
  [plan.capacity, plan.waitlistCapacity].forEach(function(value: number): void {
    if (!isFinite(value) || value < 0 || Math.floor(value) !== value) { throw new Error('Capacities must be nonnegative whole numbers.'); }
  });
  if (!plan.capacity || !plan.subjects.length) { throw new Error('Set a positive capacity and at least one subject.'); }
  var keys: string[] = []; var orders: number[] = [];
  plan.subjects.forEach(function(subject: IPlanSubject): void {
    if (subject.key === 'parent') { throw new Error('The Subject Key "parent" is reserved for the overall cohort record.'); }
    if (!/^[A-Za-z0-9][A-Za-z0-9_.-]{0,99}$/.test(subject.key) || !subject.title.trim() || keys.indexOf(subject.key) >= 0
      || !isFinite(subject.order) || subject.order < 1 || Math.floor(subject.order) !== subject.order || orders.indexOf(subject.order) >= 0) {
      throw new Error('Subjects require unique stable keys, unique positive whole-number order values and titles.');
    }
    keys.push(subject.key); orders.push(subject.order);
    [subject.days, subject.hours, subject.minutes].forEach(function(value: number): void {
      if (!isFinite(value) || value < 0 || Math.floor(value) !== value) { throw new Error('Duration components must be nonnegative whole numbers.'); }
    });
    if (durationMinutes(subject, settings) <= 0) { throw new Error('Each subject must have a positive duration.'); }
  });
}

export function durationMinutes(subject: IPlanSubject, settings: IPlanningSettings): number {
  return subject.days * settings.hoursPerDay * 60 + subject.hours * 60 + subject.minutes;
}

function nextDate(date: string): string { return new Date(Date.parse(date + 'T00:00:00Z') + 86400000).toISOString().slice(0, 10); }
function minuteClock(minutes: number): string { return pad(Math.floor(minutes / 60)) + ':' + pad(minutes % 60); }

export function previewPlan(plan: IEventPlan, settings: IPlanningSettings, start: string,
  decision: IPlanningDecision, browser?: string): ISchedulePreview {
  validatePlanningSettings(settings); validateEventPlan(plan, settings);
  var zone = resolvePlanningTimezone(settings.timezone, browser);
  planningInstant(start, zone);
  var date = start.slice(0, 10); var minute = clockMinutes(start.slice(11));
  var dayStart = clockMinutes(settings.start); var dayEnd = clockMinutes(settings.end);
  var breaks = settings.breaks.slice().sort(function(a: IPlanningBreak, b: IPlanningBreak): number {
    return clockMinutes(a.start) - clockMinutes(b.start);
  });
  var result: ISchedulePreview = { timezone: zone, subjects: [], warnings: [], blocked: false };
  var iterations = 0;
  var warn = function(text: string): void { if (result.warnings.indexOf(text) < 0) { result.warnings.push(text); } };
  plan.subjects.slice().sort(function(a: IPlanSubject, b: IPlanSubject): number { return a.order - b.order; })
    .forEach(function(subject: IPlanSubject): void {
      var override = decision.startOverrides && Object.prototype.hasOwnProperty.call(decision.startOverrides, subject.key)
        ? decision.startOverrides[subject.key] : undefined;
      if (override) {
        var proposed = planningInstant(override, zone);
        if (Date.parse(proposed) < Date.parse(planningInstant(date + 'T' + minuteClock(minute), zone))) {
          throw new Error(subject.title + ': a manual start cannot overlap or precede the previous subject.');
        }
        date = override.slice(0, 10); minute = clockMinutes(override.slice(11));
        warn(subject.title + ': manual start override ' + override + '.');
      }
      var remaining = durationMinutes(subject, settings);
      var scheduled: IScheduledSubject = { key: subject.key, title: subject.title, minutes: remaining, segments: [] };
      while (remaining > 0 && !result.blocked) {
        iterations++;
        if (iterations > 10000) { throw new Error('The plan exceeds the supported scheduling preview size.'); }
        var excluded = settings.exclusions.filter(function(item: IPlanningExclusion): boolean { return item.date === date; })[0];
        var nonWorking = settings.weekdays.indexOf(new Date(date + 'T00:00:00Z').getUTCDay()) < 0;
        if (excluded || nonWorking) {
          warn(date + ': ' + (excluded ? excluded.title : 'Non-Working Day')
            + (excluded ? decision.includeExcludedDates ? ' (included by override)' : ' (skipped)'
              : decision.includeNonWorkingDays ? ' (included by override)' : ' (skipped)'));
          if (excluded && !decision.includeExcludedDates || nonWorking && !decision.includeNonWorkingDays) {
            date = nextDate(date); minute = dayStart; continue;
          }
        }
        if (minute < dayStart) { warn(subject.title + ': start adjusted to the working-day start.'); minute = dayStart; }
        if (minute >= dayEnd && decision.continuation !== 'overtime') {
          warn(subject.title + ': exceeds the working day by ' + remaining + ' instructional minutes.');
          if (decision.continuation === 'stop') { result.blocked = true; break; }
          date = nextDate(date); minute = dayStart; continue;
        }
        var currentBreak = breaks.filter(function(item: IPlanningBreak): boolean {
          return minute >= clockMinutes(item.start) && minute < clockMinutes(item.end);
        })[0];
        if (currentBreak) { minute = clockMinutes(currentBreak.end); continue; }
        var nextBreak = breaks.filter(function(item: IPlanningBreak): boolean { return clockMinutes(item.start) > minute; })[0];
        var limit = nextBreak ? clockMinutes(nextBreak.start) : dayEnd;
        var available = limit - minute;
        if (remaining > available) {
          var conflict = subject.title + ': exceeds ' + (nextBreak ? nextBreak.title : 'the working day')
            + ' by ' + (remaining - available) + ' instructional minutes.';
          warn(conflict);
          if (decision.continuation === 'stop') { result.blocked = true; break; }
          if (!nextBreak && decision.continuation === 'overtime') {
            if (minute + remaining > 1439) { throw new Error(subject.title + ': same-day overtime would cross midnight. Choose continuation or reconfigure.'); }
            limit = minute + remaining; available = remaining;
          }
        }
        var take = Math.min(available, remaining);
        if (take <= 0) { throw new Error('No scheduling window remains. Reconfigure the daily window or overtime decision.'); }
        var segment = { start: planningInstant(date + 'T' + minuteClock(minute), zone),
          end: planningInstant(date + 'T' + minuteClock(minute + take), zone) };
        if ((Date.parse(segment.end) - Date.parse(segment.start)) / 60000 !== take) {
          throw new Error(subject.title + ': a timezone clock change falls inside this segment. Reconfigure its time so instructional minutes remain exact.');
        }
        scheduled.segments.push(segment);
        remaining -= take; minute += take;
        if (remaining > 0 && nextBreak && minute === limit) { minute = clockMinutes(nextBreak.end); }
        else if (remaining > 0 && minute >= dayEnd) { date = nextDate(date); minute = dayStart; }
      }
      result.subjects.push(scheduled);
    });
  return result;
}

export function federalPlanningHolidays(year: number): IPlanningExclusion[] {
  if (Math.floor(year) !== year || year < 1900 || year > 9998) { throw new Error('Choose a holiday year between 1900 and 9998.'); }
  var holidays: IPlanningExclusion[] = [];
  var fixed = function(y: number, month: number, day: number, title: string): void {
    var date = new Date(Date.UTC(y, month - 1, day)); var weekday = date.getUTCDay();
    date.setUTCDate(date.getUTCDate() + (weekday === 6 ? -1 : weekday === 0 ? 1 : 0));
    if (date.getUTCFullYear() === year) { holidays.push({ date: date.toISOString().slice(0, 10), title: title + ' (Observed)' }); }
  };
  var nth = function(month: number, weekday: number, occurrence: number, title: string): void {
    var date = new Date(Date.UTC(year, month - 1, 1));
    var day = 1 + (weekday - date.getUTCDay() + 7) % 7 + (occurrence - 1) * 7;
    holidays.push({ date: year + '-' + pad(month) + '-' + pad(day), title: title });
  };
  [year - 1, year, year + 1].forEach(function(y: number): void {
    fixed(y, 1, 1, "New Year's Day"); fixed(y, 6, 19, 'Juneteenth');
    fixed(y, 7, 4, 'Independence Day'); fixed(y, 11, 11, 'Veterans Day'); fixed(y, 12, 25, 'Christmas Day');
  });
  nth(1, 1, 3, 'Martin Luther King Jr. Day'); nth(2, 1, 3, "Washington's Birthday");
  var memorial = new Date(Date.UTC(year, 5, 0)); memorial.setUTCDate(memorial.getUTCDate() - (memorial.getUTCDay() + 6) % 7);
  holidays.push({ date: memorial.toISOString().slice(0, 10), title: 'Memorial Day' });
  nth(9, 1, 1, 'Labor Day'); nth(10, 1, 2, 'Columbus Day'); nth(11, 4, 4, 'Thanksgiving Day');
  return holidays.sort(function(a: IPlanningExclusion, b: IPlanningExclusion): number { return a.date.localeCompare(b.date); });
}

export function addHolidayYear(settings: IPlanningSettings, year: number): IPlanningSettings {
  var currentYear = new Date().getFullYear();
  if (!isFinite(year) || Math.floor(year) !== year || year < currentYear || year > 9998) {
    throw new Error('Choose a whole holiday year from ' + currentYear + ' through 9998.');
  }
  if (settings.holidayYears.indexOf(year) >= 0) { throw new Error('This year was already initialized. Edit its exclusions without restoring removed holidays.'); }
  return { ...settings, holidayYears: settings.holidayYears.concat([year]),
    exclusions: settings.exclusions.concat(federalPlanningHolidays(year).filter(function(holiday: IPlanningExclusion): boolean {
      return !settings.exclusions.some(function(existing: IPlanningExclusion): boolean { return existing.date === holiday.date; });
    })) };
}

export function planningCsv(rows: string[][]): string {
  return '\uFEFF' + rows.map(function(row: string[]): string {
    return row.map(function(value: string): string {
      var safe = /^[=+\-@\t\r]/.test(value) ? "'" + value : value;
      return '"' + safe.replace(/"/g, '""') + '"';
    }).join(',');
  }).join('\r\n');
}

export function parsePlanningCsv(source: string): string[][] {
  var rows: string[][] = []; var row: string[] = []; var cell = ''; var quoted = false; var closed = false;
  var text = source.replace(/^\uFEFF/, '');
  for (var index = 0; index < text.length; index++) {
    var character = text.charAt(index);
    if (quoted) {
      if (character === '"') {
        if (text.charAt(index + 1) === '"') { cell += '"'; index++; } else { quoted = false; closed = true; }
      } else { cell += character; }
    } else if (character === ',' || character === '\r' || character === '\n') {
      row.push(cell); cell = ''; closed = false;
      if (character !== ',') {
        rows.push(row); row = [];
        if (character === '\r' && text.charAt(index + 1) === '\n') { index++; }
      }
    } else if (character === '"' && !cell && !closed) { quoted = true; }
    else {
      if (closed || character === '"') { throw new Error('Malformed CSV quoting.'); }
      cell += character;
    }
  }
  if (quoted) { throw new Error('CSV contains an unclosed quoted field.'); }
  if (cell || row.length || closed) { row.push(cell); rows.push(row); }
  if (rows.length < 2 || rows[0].some(function(header: string, i: number): boolean {
    return !header.trim() || rows[0].indexOf(header) !== i;
  }) || rows.some(function(value: string[]): boolean { return value.length !== rows[0].length; })) {
    throw new Error('CSV requires unique nonempty headers and consistent column counts.');
  }
  return rows;
}

import { IEventPlan, IPlanSubject, IPlanningSettings, validateEventPlan } from './planning';

export var planImportColumns = ['Plan Key', 'Plan Title', 'Subject Key', 'Subject Title', 'Order', 'Days', 'Hours', 'Minutes',
  'Location Details', 'Capacity', 'Waitlist Capacity', 'Exposed', 'Allow Unregister'];
export interface IPlanImportReview {
  plans: IEventPlan[];
  changes: string[];
  missing: string[];
}
export function reviewPlanImport(rows: string[][], mapping: { [field: string]: string }, current: IEventPlan[],
  settings: IPlanningSettings): IPlanImportReview {
  var headers = rows[0];
  var required = ['Plan Key', 'Plan Title', 'Subject Key', 'Subject Title', 'Order'];
  required.forEach(function(field: string): void {
    if (headers.indexOf(mapping[field]) < 0) { throw new Error('Map the required column: ' + field); }
  });
  var result: IPlanImportReview = { plans: [], changes: [], missing: [] };
  var seen: string[] = [];
  rows.slice(1).forEach(function(row: string[], index: number): void {
    var value = function(field: string): string {
      var column = headers.indexOf(mapping[field]);
      return column < 0 ? '' : row[column].trim();
    };
    var numeric = function(field: string, fallback: number): number {
      var text = value(field);
      if (text && !/^\d+$/.test(text)) { throw new Error('CSV row ' + (index + 2) + ': ' + field + ' must be a nonnegative whole number.'); }
      return text ? Number(text) : fallback;
    };
    var booleanValue = function(field: string, fallback: boolean): boolean {
      var text = value(field).toLowerCase();
      if (!text) { return fallback; }
      if (['true', 'false', '1', '0', 'yes', 'no'].indexOf(text) < 0) { throw new Error('CSV row ' + (index + 2) + ': invalid ' + field + '.'); }
      return ['true', '1', 'yes'].indexOf(text) >= 0;
    };
    var key = value('Plan Key'); var subjectKey = value('Subject Key'); var identity = key + ':' + subjectKey;
    if (seen.indexOf(identity) >= 0) { throw new Error('Duplicate CSV plan/subject key: ' + identity); }
    seen.push(identity);
    var original = current.filter(function(plan: IEventPlan): boolean { return plan.key === key; })[0];
    var plan = result.plans.filter(function(item: IEventPlan): boolean { return item.key === key; })[0];
    if (!plan) {
      plan = original ? { ...original, subjects: original.subjects.slice() } : {
        key: key, title: value('Plan Title'), revision: 0, capacity: 20, waitlistCapacity: 5,
        exposed: false, allowUnregister: false, subjects: []
      };
      plan.title = value('Plan Title'); plan.capacity = numeric('Capacity', plan.capacity);
      plan.waitlistCapacity = numeric('Waitlist Capacity', plan.waitlistCapacity);
      plan.exposed = booleanValue('Exposed', plan.exposed); plan.allowUnregister = booleanValue('Allow Unregister', plan.allowUnregister);
      result.plans.push(plan);
    } else if (plan.title !== value('Plan Title') || plan.capacity !== numeric('Capacity', plan.capacity)
      || plan.waitlistCapacity !== numeric('Waitlist Capacity', plan.waitlistCapacity)
      || plan.exposed !== booleanValue('Exposed', plan.exposed) || plan.allowUnregister !== booleanValue('Allow Unregister', plan.allowUnregister)) {
      throw new Error('CSV rows disagree about overall plan settings: ' + key);
    }
    var existing = plan.subjects.filter(function(item: IPlanSubject): boolean { return item.key === subjectKey; })[0];
    var subject: IPlanSubject = { key: subjectKey, title: value('Subject Title'), order: numeric('Order', 0),
      days: numeric('Days', existing ? existing.days : 0), hours: numeric('Hours', existing ? existing.hours : 0),
      minutes: numeric('Minutes', existing ? existing.minutes : 0), location: value('Location Details') || (existing ? existing.location : '') };
    if (!existing) { plan.subjects.push(subject); result.changes.push('Add ' + identity); }
    else if (JSON.stringify(subject) !== JSON.stringify(existing)) {
      plan.subjects = plan.subjects.map(function(item: IPlanSubject): IPlanSubject { return item.key === subjectKey ? subject : item; });
      result.changes.push('Update ' + identity);
    }
  });
  current.forEach(function(plan: IEventPlan): void {
    plan.subjects.forEach(function(subject: IPlanSubject): void {
      var identity = plan.key + ':' + subject.key;
      if (seen.indexOf(identity) < 0) { result.missing.push(identity + ' (kept; omission is not deletion)'); }
    });
  });
  result.plans = result.plans.filter(function(plan: IEventPlan): boolean {
    validateEventPlan(plan, settings);
    var original = current.filter(function(item: IEventPlan): boolean { return item.key === plan.key; })[0];
    if (!original || JSON.stringify(plan) !== JSON.stringify(original)) { return true; }
    return false;
  });
  return result;
}

export function eventPlansCsvRows(plans: IEventPlan[]): string[][] {
  return [planImportColumns].concat(plans.reduce(function(rows: string[][], plan: IEventPlan): string[][] {
    return rows.concat(plan.subjects.map(function(subject: IPlanSubject): string[] {
      return [plan.key, plan.title, subject.key, subject.title, String(subject.order), String(subject.days),
        String(subject.hours), String(subject.minutes), subject.location, String(plan.capacity),
        String(plan.waitlistCapacity), String(plan.exposed), String(plan.allowUnregister)];
    }));
  }, []));
}

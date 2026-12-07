export const draftKey = 'pesterSequenceV1';
export const defaultsKey = 'pesterDefaultsV1';
export const themeKey = 'pesterThemeV1';
export const planHeader = 'x-pester-plan';
export const minuteTestRef = 'test-1m-v1';
export const maxEmails = 10;
export const themes = ['blue', 'forest', 'plum', 'midnight'];

export function defaultPlan() {
  return {
    version: 2,
    intervalDays: 3,
    weekdaysOnly: true,
    end: { businessDays: 60 },
    afterLast: 'cycle',
    holidays: [],
    requestReceipt: false,
    emails: [
      { subject: '', body: "Hi,\n\nHave you had a chance to look over the estimate I sent? If you have questions or would like to change anything, I’m happy to help." },
      { subject: '', body: "Hi,\n\nI wanted to check in on your estimate. Would you like to move forward, see a revision, or have a little more time to decide?" },
      { subject: '', body: "Hi,\n\nIs this project still on your calendar? Let me know whether you’d like us to keep the estimate open or revisit it down the road." },
    ],
  };
}

export function isDay(value) {
  if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
  const when = new Date(value + 'T12:00:00Z');
  return Number.isFinite(when.getTime()) && when.toISOString().slice(0, 10) === value;
}

function positiveInteger(value) {
  return Number.isSafeInteger(value) && value > 0;
}

export function validatePlan(plan) {
  if (plan?.version !== 1 && plan?.version !== 2) throw new Error('This settings version is unsupported.');
  if (!positiveInteger(plan.intervalDays)) throw new Error('Enter a whole number of days between emails, starting at 1.');
  const legacy = plan.version === 1;
  const afterLast = legacy ? (plan.repeatLast ? 'last' : 'stop') : plan.afterLast;
  if (typeof plan.weekdaysOnly !== 'boolean' || (legacy && typeof plan.repeatLast !== 'boolean') ||
      !['cycle', 'last', 'stop'].includes(afterLast)) throw new Error('Choose the scheduling options again.');
  const end = plan.end;
  if (!end || Object.keys(end).length !== 1 ||
      !(positiveInteger(end.days) || positiveInteger(end.businessDays) || isDay(end.date))) {
    throw new Error('Choose a valid end date or a whole number of days.');
  }
  if (!Array.isArray(plan.emails) || plan.emails.length < 1 || plan.emails.length > maxEmails) throw new Error('Choose between one and ten reminder emails.');
  for (const [index, email] of plan.emails.entries()) {
    if (typeof email?.body !== 'string' || !email.body.trim()) throw new Error('Enter a message for email ' + (index + 1) + '.');
    if (typeof email.subject !== 'string' || /[\u0000-\u001f\u007f]/.test(email.subject)) throw new Error('Use one line for each email subject.');
  }
  const holidays = legacy ? [] : plan.holidays;
  const requestReceipt = legacy ? false : plan.requestReceipt;
  if (!Array.isArray(holidays) || !holidays.every(isDay)) throw new Error('Enter each office closure as YYYY-MM-DD.');
  if (typeof requestReceipt !== 'boolean') throw new Error('Choose the read receipt option again.');
  const normalized = { version: 2, intervalDays: plan.intervalDays, weekdaysOnly: plan.weekdaysOnly,
    end: end.date ? {date: end.date} : end.businessDays ? {businessDays: end.businessDays} : {days: end.days},
    afterLast, holidays: [...new Set(holidays)].sort(), requestReceipt,
    emails: plan.emails.map(({subject, body}) => ({subject, body})) };
  // The mailbox also needs space for other roaming settings, including the theme.
  if (new TextEncoder().encode(JSON.stringify(normalized)).length > 24 * 1024) throw new Error('Shorten the message set to fit the 24 KB available for defaults.');
  return normalized;
}

export async function planId(plan) {
  const bytes = new TextEncoder().encode(JSON.stringify(validatePlan(plan)));
  const digest = new Uint8Array(await globalThis.crypto.subtle.digest('SHA-256', bytes));
  return Array.from(digest, byte => byte.toString(16).padStart(2, '0')).join('');
}

function moveDays(day, count, weekdaysOnly = false) {
  const date = new Date(day + 'T12:00:00Z');
  const move = n => date.setUTCDate(date.getUTCDate() + n);
  if (weekdaysOnly) {
    // Count a weekend start from Friday. A one-weekday wait then ends on Monday.
    if (date.getUTCDay() === 0) move(-2);
    if (date.getUTCDay() === 6) move(-1);
    move(Math.floor(count / 5) * 7);
    for (let i = 0; i < count % 5; i++) move(date.getUTCDay() === 5 ? 3 : 1);
  } else {
    move(count);
  }
  if (!Number.isFinite(date.getTime()) || date.getUTCFullYear() > 9999 || date.getUTCFullYear() < 0) return null;
  return date.toISOString().slice(0, 10);
}

function scheduledDay(start, count, business, holidays) {
  let end = moveDays(start, count, business);
  if (!business || !holidays?.length) return end;
  for (const closed of holidays) {
    if (!end || closed > end) break;
    const weekday = new Date(closed + 'T12:00:00Z').getUTCDay();
    if (closed > start && weekday > 0 && weekday < 6) end = moveDays(end, 1, true);
  }
  return end;
}

export function endDay(plan, sentOn) {
  if (!isDay(sentOn)) throw new Error('Choose a valid estimate send date.');
  const end = plan.end.date ?? scheduledDay(sentOn, plan.end.businessDays ?? plan.end.days, Boolean(plan.end.businessDays), plan.holidays);
  if (!end) throw new Error('Choose an end date within the calendar range.');
  return end;
}

// Dates supplied by the sender are calendar dates in the sending mailbox’s time zone.
// sentCount counts successful reminder sends only. The original estimate is step zero.
export function nextReminder(plan, { sentOn, sentCount = 0, lastSentOn, asOf = sentOn, replied = false }) {
  plan = validatePlan(plan);
  const end = endDay(plan, sentOn);
  if (!Number.isSafeInteger(sentCount) || sentCount < 0 || !isDay(asOf) ||
      (sentCount > 0 && (!isDay(lastSentOn) || lastSentOn < sentOn || lastSentOn > asOf))) {
    throw new Error('The reminder history has an invalid date or send count.');
  }
  if (replied || asOf > end || (sentCount >= plan.emails.length && plan.afterLast === 'stop')) return null;
  let dueOn = scheduledDay(sentCount ? lastSentOn : sentOn, plan.intervalDays, plan.weekdaysOnly, plan.holidays);
  if (!dueOn) return null;
  if (dueOn < asOf) {
    dueOn = asOf;
    const weekday = new Date(dueOn + 'T12:00:00Z').getUTCDay();
    if (plan.weekdaysOnly && (weekday === 0 || weekday === 6 || plan.holidays.includes(dueOn))) {
      dueOn = scheduledDay(dueOn, 1, true, plan.holidays);
    }
  }
  if (!dueOn || dueOn > end) return null;
  const templateIndex = plan.afterLast === 'cycle' ? sentCount % plan.emails.length : Math.min(sentCount, plan.emails.length - 1);
  return { dueOn, templateIndex, email: plan.emails[templateIndex] };
}

export function previewSchedule(plan, sentOn, limit = 4) {
  const reminders = [];
  let lastSentOn = sentOn;
  for (let sentCount = 0; sentCount <= limit; sentCount++) {
    const next = nextReminder(plan, { sentOn, lastSentOn, asOf: lastSentOn, sentCount });
    if (!next) return { reminders, more: false, end: endDay(plan, sentOn) };
    if (sentCount === limit) return { reminders, more: true, end: endDay(plan, sentOn) };
    reminders.push(next);
    lastSentOn = next.dueOn;
  }
}

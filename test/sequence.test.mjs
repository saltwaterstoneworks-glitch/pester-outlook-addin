import test from 'node:test';
import assert from 'node:assert/strict';
import { defaultPlan, endDay, nextReminder, previewSchedule, validatePlan } from '../sequence.mjs';

test('default is 20 slots from day 3 through business day 60', () => {
  const plan = defaultPlan();
  const schedule = previewSchedule(plan, '2026-12-04', 25);
  assert.deepEqual(schedule.reminders.slice(0,3).map(x => x.dueOn), ['2026-12-09', '2026-12-14', '2026-12-17']);
  assert.deepEqual(schedule.reminders.slice(0,3).map(x => x.email), plan.emails);
  assert.equal(schedule.more, false);
  assert.equal(schedule.reminders.length, 20);
  assert.equal(schedule.end, '2027-02-26');
  assert.equal(schedule.reminders.at(-1).dueOn,schedule.end);
});

test('calendar presets and arbitrary durations count from the actual estimate send date', () => {
  for (const [days, expected] of [[30, '2027-01-03'], [60, '2027-02-02'], [90, '2027-03-04'], [19, '2026-12-23']]) {
    const plan = { ...defaultPlan(), end: { days } };
    assert.equal(endDay(plan, '2026-12-04'), expected);
  }
  assert.equal(endDay({ ...defaultPlan(), end: { days: 1 } }, '2028-02-28'), '2028-02-29');
});

test('a specified date is inclusive and can leave zero reminders', () => {
  const plan = { ...defaultPlan(), intervalDays: 2, weekdaysOnly: false, end: { date: '2026-12-08' } };
  assert.deepEqual(previewSchedule(plan, '2026-12-04').reminders.map(x => x.dueOn), ['2026-12-06', '2026-12-08']);
  assert.deepEqual(previewSchedule(plan, '2026-12-08').reminders, []);
  assert.deepEqual(previewSchedule(plan, '2026-12-10').reminders, []);
});

test('weekend estimates and daylight-saving boundaries keep mailbox calendar dates', () => {
  const plan = { ...defaultPlan(), intervalDays: 1 };
  for (const day of ['2026-03-06', '2026-03-07', '2026-03-08']) {
    assert.equal(nextReminder(plan, { sentOn: day }).dueOn, '2026-03-09');
  }
  assert.equal(nextReminder(plan, { sentOn: '2026-10-30' }).dueOn, '2026-11-02');
  assert.equal(nextReminder({ ...plan, weekdaysOnly: false }, { sentOn: '2026-03-07' }).dueOn, '2026-03-08');
});

test('weekday calculation agrees with day-by-day counting for full weeks and weekends', () => {
  for (let start = 1; start <= 7; start++) {
    const day = '2026-12-0' + start;
    for (let count = 1; count <= 16; count++) {
      const date = new Date(day + 'T12:00:00Z');
      let remaining = count;
      while (remaining > 0) {
        date.setUTCDate(date.getUTCDate() + 1);
        if (![0, 6].includes(date.getUTCDay())) remaining--;
      }
      const plan = { ...defaultPlan(), intervalDays: count, end: { days: 90 } };
      assert.equal(nextReminder(plan, { sentOn: day }).dueOn, date.toISOString().slice(0, 10));
    }
  }
});

test('repeating reuses only the final template and still honors the end date and a reply', () => {
  const plan = { ...defaultPlan(), intervalDays: 1, weekdaysOnly: false, afterLast: 'last', end: { days: 5 } };
  plan.emails[2] = { subject: 'Project timing', body: 'Would another week work?' };
  const all = previewSchedule(plan, '2026-12-04', 10);
  assert.deepEqual(all.reminders.map(x => x.templateIndex), [0, 1, 2, 2, 2]);
  assert.deepEqual(all.reminders[4].email, plan.emails[2]);
  assert.equal(previewSchedule(plan, '2026-12-04', 4).more, true);
  assert.equal(nextReminder(plan, { sentOn: '2026-12-04', asOf: '2026-12-10' }), null);
  assert.equal(nextReminder(plan, { sentOn: '2026-12-04', replied: true }), null);
});

test('after downtime, resume on an allowed day and space from the last actual send', () => {
  const plan = { ...defaultPlan(), intervalDays: 2 };
  assert.equal(nextReminder(plan, { sentOn: '2026-12-01', asOf: '2026-12-05' }).dueOn, '2026-12-07');
  assert.equal(nextReminder(plan, { sentOn: '2026-12-01', sentCount: 1, lastSentOn: '2026-12-07', asOf: '2026-12-07' }).dueOn, '2026-12-09');
  assert.throws(() => nextReminder(plan, { sentOn: '2026-12-01', sentCount: 1 }), /history/);
});

test('reject incomplete, unsupported and oversized settings', () => {
  const plan = defaultPlan();
  for (const changes of [{ version: 0 }, { intervalDays: 0 }, { intervalDays: 1.5 }, { weekdaysOnly: 'yes' },
    { end: { date: '2026-02-30' } }, { end: { days: 0 } }, { end: { days: 30, date: '2027-01-01' } },
    { emails: [] }, { emails: [{ subject: 'Invalid\nline', body: 'Hi' }] }, { emails: [{ subject: '', body: ' ' }] },
    { emails: [{ subject: '', body: 'x'.repeat(25000) }] }]) {
    assert.throws(() => validatePlan({ ...plan, ...changes }));
  }
});

test('ten saved messages cycle twice and an eleventh is rejected', () => {
  const emails = Array.from({length:10},(_,i)=>({subject:'Message '+(i+1),body:('Personalized note '+i+' ').repeat(35)}));
  const plan=validatePlan({...defaultPlan(),emails});
  const all=previewSchedule(plan,'2026-12-07',25);
  assert.deepEqual(all.reminders.map(r=>r.email.subject), [...emails,...emails].map(e=>e.subject));
  assert.throws(()=>validatePlan({...plan,emails:[...emails,emails[0]]}),/ten/);
});

test('office closures extend the interval and business cutoff, including consecutive closures',()=>{
  const plan={...defaultPlan(),end:{businessDays:3},holidays:['2026-12-10','2026-12-11','2026-12-12','2026-12-14']};
  assert.equal(endDay(validatePlan(plan),'2026-12-08'),'2026-12-16');
  assert.equal(nextReminder(plan,{sentOn:'2026-12-08'}).dueOn,'2026-12-16');
  assert.equal(nextReminder({...plan,end:{days:3}},{sentOn:'2026-12-08'}),null);
});

test('legacy plans preserve calendar windows and their previous end-of-list behavior',()=>{
  const plan={version:1,intervalDays:3,weekdaysOnly:true,end:{days:30},repeatLast:false,emails:defaultPlan().emails};
  assert.equal(validatePlan(plan).afterLast,'stop');
  assert.equal(previewSchedule(plan,'2026-12-04',30).reminders.length,3);
  assert.equal(endDay(validatePlan(plan),'2026-12-04'),'2027-01-03');
  assert.equal(validatePlan({...plan,repeatLast:true}).afterLast,'last');
});

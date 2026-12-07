import { endDay, isDay, maxEmails, planId, previewSchedule, validatePlan } from './sequence.mjs?v=6';
import { outlookStore, previewStore } from './settings-store.mjs?v=6';

const $ = id => document.getElementById(id);
const editor = $('editor');
const loadStatus = $('load-status');
const status = $('save-status');
const cards = $('emails');
const dayMode = editor.elements['day-mode'];
const endPresets = [...$('end-rule').querySelectorAll('[data-days]')];
const query = new URLSearchParams(location.search);
const isPreview = document.documentElement.hasAttribute('data-preview') || query.get('preview') === '1';
const formatDate = new Intl.DateTimeFormat(undefined, { weekday: 'short', month: 'short', day: 'numeric', year: 'numeric', timeZone: 'UTC' });
let store;
let saved;
let busy = false;
let previewLimit = 4;

function today() {
  const d = new Date();
  return [d.getFullYear(), String(d.getMonth() + 1).padStart(2, '0'), String(d.getDate()).padStart(2, '0')].join('-');
}
function dateLabel(day) {
  return formatDate.format(new Date(day + 'T12:00:00Z'));
}
function make(tag, className, value) {
  const node = document.createElement(tag);
  node.className = className;
  node.textContent = value;
  return node;
}
function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
  editor.querySelector('input[name="theme"][value="' + theme + '"]').checked = true;
}
function updateScheduleFields() {
  const business = dayMode.value === 'business';
  const rule = $('end-rule').value;
  for (const option of endPresets) {
    option.textContent = 'After ' + option.value + (business ? ' business days' : ' calendar days');
  }
  $('duration-field').hidden = !['days', 'business'].includes(rule);
  $('duration-label').textContent = rule === 'business' ? 'Number of business days' : 'Number of calendar days';
  $('date-field').hidden = rule !== 'date';
  $('closures').hidden = !business && rule !== 'business';
}
function updateCards() {
  const all = [...cards.children];
  $('add-email').disabled = all.length >= maxEmails;
  $('add-email').textContent = all.length >= maxEmails ? '10 of 10 emails' : '+ Add email';
  all.forEach((card, i) => {
    card.querySelector('.email-number').textContent = 'Email ' + (i + 1);
    card.querySelector('.email-subtitle').textContent = card.querySelector('.subject').value.trim() || 'Estimate subject';
    card.querySelector('.remove').hidden = all.length === 1;
    card.querySelector('.remove').setAttribute('aria-label', 'Remove email ' + (i + 1));
  });
}
function appendEmail(email, open = false) {
  const card = $('email-template').content.firstElementChild.cloneNode(true);
  card.open = open;
  card.querySelector('.subject').value = email.subject;
  card.querySelector('.body').value = email.body;
  cards.append(card);
  return card;
}
function showPlan(plan) {
  $('interval').value = plan.intervalDays;
  dayMode.value = plan.weekdaysOnly ? 'business' : 'calendar';
  $('after-last').value = plan.afterLast;
  $('receipt').checked = plan.requestReceipt;
  $('holidays').value = plan.holidays.join('\n');
  const duration = plan.end.businessDays ?? plan.end.days;
  $('duration').value = duration ?? 60;
  $('end-date').value = plan.end.date ?? '';
  const endUsesBusinessDays = Boolean(plan.end.businessDays);
  const matchesPreset = endUsesBusinessDays === plan.weekdaysOnly && endPresets.some(option => Number(option.value) === duration);
  $('end-rule').value = plan.end.date ? 'date' : matchesPreset ? String(duration) : endUsesBusinessDays ? 'business' : 'days';
  updateScheduleFields();
  cards.replaceChildren();
  plan.emails.forEach((email, index) => appendEmail(email, index === 0));
  updateCards();
  renderTimeline();
}
function readPlan() {
  const rule = $('end-rule').value;
  const emails = [...cards.children].map(card => ({
    subject: card.querySelector('.subject').value.trim(),
    body: card.querySelector('.body').value.trim(),
  }));
  const weekdaysOnly = dayMode.value === 'business';
  let end;
  if (rule === 'date') {
    end = { date: $('end-date').value };
  } else {
    const custom = rule === 'days' || rule === 'business';
    const endUnit = (custom ? rule === 'business' : weekdaysOnly) ? 'businessDays' : 'days';
    end = { [endUnit]: custom ? $('duration').valueAsNumber : Number(rule) };
  }
  return validatePlan({
    version: 2, intervalDays: $('interval').valueAsNumber, weekdaysOnly,
    end, afterLast: $('after-last').value, holidays: $('holidays').value.split(/[\s,]+/).filter(Boolean), requestReceipt: $('receipt').checked, emails,
  });
}
function timelineEvent(list, title, day) {
  const entry = document.createElement('li');
  entry.append(make('span', 'event-name', title));
  const time = make('time', 'event-date', dateLabel(day));
  time.dateTime = day;
  entry.append(time);
  list.append(entry);
}
function renderTimeline() {
  const area = $('timeline');
  try {
    const plan = readPlan();
    const sentOn = $('sent-on').value;
    const schedule = previewSchedule(plan, sentOn, previewLimit);
    $('expand-preview').hidden = !schedule.more && previewLimit === 4;
    $('expand-preview').textContent = schedule.more ? 'Show more dates' : 'Show fewer dates';
    const list = document.createElement('ol');
    list.className = 'timeline';
    timelineEvent(list, 'Estimate sent', sentOn);
    for (const [index, reminder] of schedule.reminders.entries()) {
      const number = reminder.templateIndex + 1;
      const label = index >= plan.emails.length ? 'Repeat email ' + number : 'Email ' + number;
      const subject = reminder.email.subject;
      timelineEvent(list, subject ? label + ' · ' + subject : label, reminder.dueOn);
    }
    area.replaceChildren(list);
    if (schedule.more) area.append(make('p', 'preview-note', 'Showing the first ' + schedule.reminders.length + ' reminders.'));
    if (!schedule.reminders.length) area.append(make('p', 'preview-note', 'No reminders fall inside this window.'));
    area.append(make('p', 'end-line', 'Follow-ups end ' + dateLabel(schedule.end)));
  } catch (error) {
    $('expand-preview').hidden = true;
    area.replaceChildren(make('p', 'preview-note', error.message));
  }
}
function previewStorage() {
  try { return localStorage; } catch { return null; }
}
async function getOffice() {
  if (!globalThis.Office) {
    await new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = 'https://appsforoffice.microsoft.com/lib/1/hosted/office.js';
      script.onload = resolve;
      script.onerror = () => reject(new Error('The Outlook connection could not load. Reopen Pester to try again.'));
      document.head.append(script);
    });
  }
  const info = await Office.onReady();
  if (info.host !== Office.HostType.Outlook) throw new Error('Open Pester from an Outlook draft to change mailbox settings.');
  return Office;
}

async function save(action, success) {
  if (busy) return;
  busy = true;
  editor.inert = true;
  try {
    await action();
    status.textContent = success;
  } catch (error) {
    status.textContent = error.message;
  } finally {
    editor.inert = false;
    busy = false;
  }
}
function checkedPlan() {
  const plan = readPlan();
  const starts = store.preview ? $('sent-on').value : today();
  if (!isDay(starts)) throw new Error('Choose a valid estimate send date.');
  if (endDay(plan, starts) < starts) throw new Error('Choose an end date on or after the estimate send date.');
  return plan;
}

$('expand-preview').addEventListener('click', () => {
  if ($('expand-preview').textContent === 'Show fewer dates') previewLimit = 4;
  else previewLimit += 24;
  renderTimeline();
});
async function downloadPlan(plan) {
  const id = await planId(plan);
  const url = URL.createObjectURL(new Blob([JSON.stringify(plan, null, 2)], {type:'application/json'}));
  const link = document.createElement('a');
  link.href = url;
  link.download = 'Pester-plan-' + id + '.json';
  document.body.append(link);
  try { link.click(); } finally {
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }
}
$('export-plan').addEventListener('click', () => save(() => downloadPlan(checkedPlan()),
  'Sender copy prepared. Keep it in Downloads on the work PC.'));
$('import-plan').addEventListener('change', () => save(async () => {
  const input = $('import-plan');
  const file = input.files[0];
  try {
    if (!file || file.size > 100000) throw new Error('Choose a Pester plan JSON file.');
    showPlan(validatePlan(JSON.parse(await file.text())));
  } finally { input.value = ''; }
}, 'Plan opened. Choose where to save these settings.'));
editor.addEventListener('submit', event => event.preventDefault());
editor.addEventListener('input', event => {
  if (event.target.name === 'theme') return;
  if (event.target.name === 'day-mode' || event.target.id === 'end-rule') updateScheduleFields();
  if (event.target.classList.contains('subject')) updateCards();
  status.textContent = '';
  renderTimeline();
});
$('add-email').addEventListener('click', () => {
  if (cards.children.length >= maxEmails) return;
  const card = appendEmail({ subject: '', body: '' }, true);
  updateCards();
  renderTimeline();
  status.textContent = '';
  card.querySelector('.body').focus();
});
cards.addEventListener('click', event => {
  if (!event.target.closest('.remove') || cards.children.length === 1) return;
  const card = event.target.closest('details');
  const nextFocus = card.nextElementSibling ?? card.previousElementSibling;
  card.remove();
  updateCards();
  renderTimeline();
  nextFocus.querySelector('summary').focus();
  status.textContent = '';
});
editor.addEventListener('change', async event => {
  if (event.target.name !== 'theme') return;
  const theme = event.target.value;
  applyTheme(theme);
  await save(async () => {
    try {
      await store.saveTheme(theme);
      saved.theme = theme;
    } catch (error) {
      applyTheme(saved.theme);
      throw error;
    }
  }, 'Color scheme saved.');
});
$('save-defaults').addEventListener('click', () => save(async () => {
  const plan = checkedPlan();
  await store.saveDefaults(plan);
  saved.defaults = plan;
  if (!store.preview) {
    try { await downloadPlan(plan); } catch { throw new Error('Defaults saved. Use Download sender copy to finish syncing the work PC.'); }
  }
}, isPreview ? 'Defaults saved for new sample estimates.' : 'Defaults saved. Check Downloads for the sender copy, or use Download sender copy.'));
$('save-draft').addEventListener('click', () => save(async () => {
  const plan = checkedPlan();
  await store.saveDraft(plan);
  saved.draft = plan;
  if (!store.preview) {
    try { await downloadPlan(plan); } catch { throw new Error('Draft saved. Use Download sender copy to finish syncing the work PC.'); }
  }
}, isPreview ? 'Settings saved for this sample estimate.' : 'Draft saved. Check Downloads for the sender copy, or use Download sender copy.'));
$('load-defaults').addEventListener('click', () => {
  showPlan(saved.defaults);
  status.textContent = 'Your defaults are in the editor. Save them for this estimate to apply them here.';
});

try {
  if (isPreview) {
    store = previewStore(previewStorage());
    $('context').textContent = 'Settings preview';
    $('intro').textContent = store.persistent
      ? 'Try a sample estimate. Your preview settings are saved in this browser.'
      : 'Try a sample estimate. Preview settings last for this session.';
    $('save-draft').textContent = 'Save sample estimate';
  } else {
    $('intro').textContent = 'Save defaults for new estimates or personalize this draft. The work PC uses the downloaded copy of each custom plan.';
    $('back').href = query.get('mode') === 'rapid' ? 'taskpane.html?mode=rapid' : 'taskpane.html';
    $('back').hidden = false;
    store = outlookStore(await getOffice());
  }
  saved = await store.load();
  $('sent-on').value = today();
  applyTheme(saved.theme);
  showPlan(saved.draft ?? saved.defaults);
  loadStatus.hidden = true;
  editor.hidden = false;
  if (saved.missingDraft) status.textContent = 'This draft has a private plan saved on another device. Open its saved plan file to edit it here.';
  else if (saved.draft) status.textContent = 'Opened the settings saved for this estimate.';
} catch (error) {
  loadStatus.textContent = error.message || 'Settings could not be opened. Reopen Pester to try again.';
  if (!isPreview) {
    const link = make('a', '', 'Open a sample estimate');
    link.href = 'settings.html?preview=1';
    loadStatus.append(' ', link);
  }
}

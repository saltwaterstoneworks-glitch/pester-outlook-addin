import { geoffreyMailbox, rapidMarker, trackingHeader } from './tracking.js?v=2';
import { minuteTestRef, planHeader, themeKey, themes } from './sequence.mjs?v=6';
import { freezePlan } from './settings-store.mjs?v=6';

const button = document.getElementById('track-estimate');
const testButton = document.getElementById('track-test');
const status = document.querySelector('[role="status"]');
const rapid = new URLSearchParams(globalThis.location?.search).get('mode') === 'rapid';
if (rapid) {
  document.getElementById('mode-link').hidden = false;
  document.getElementById('settings-link').href = 'settings.html?v=6&mode=rapid';
}

function officeCall(invoke) {
  return new Promise((resolve, reject) => invoke((result) => {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      resolve(result.value);
    } else {
      reject(new Error(result.error?.message));
    }
  }));
}

function render(active) {
  button.textContent = active ? 'Remove tracking' : 'Track estimate';
  testButton.hidden = rapid || Boolean(active);
  if (!active) { status.textContent = ''; return; }
  if (active[0] === trackingHeader) {
    status.textContent = 'This draft has older Pester tracking. Remove tracking and mark it again for Pester Sender.';
  } else if (active[1] === minuteTestRef) {
    status.textContent = 'Marked for a one-minute test. In Pester Sender, choose “Run one-minute tests only.”';
  } else {
    status.textContent = 'Marked for your saved schedule. In Pester Sender, choose “Start regular follow-ups.”';
  }
}

try {
  const { host } = await Office.onReady();
  const theme = Office.context.roamingSettings?.get(themeKey);
  if (themes.includes(theme)) document.documentElement.dataset.theme = theme;
  const mailbox = Office.context.mailbox;
  const item = mailbox?.item;
  if (host !== Office.HostType.Outlook || !item?.internetHeaders) {
    throw new Error('Compose an email in a supported version of Outlook to use Pester.');
  }
  const workAddress = mailbox.userProfile.emailAddress.toLowerCase();
  if (rapid) {
    document.querySelector('main > p').textContent = 'Send this test estimate to yourself. Pester checks for a reply before each one-minute reminder.';
    if (workAddress !== geoffreyMailbox) throw new Error('This one-minute pilot is assigned to Geoffrey only.');
  }
  const headers = await officeCall((done) => item.internetHeaders.getAsync([trackingHeader, planHeader], done));
  const known = Object.entries(headers ?? {}).map(([name, value]) => [name.toLowerCase(), value]);
  let tracked = known.find(([name, value]) => value && (name === planHeader || name === trackingHeader)) ?? null;
  render(tracked);
  button.disabled = false;
  testButton.disabled = false;

  async function changeTracking(test) {
    if (button.disabled) return;
    button.disabled = true;
    testButton.disabled = true;
    try {
      if (tracked) {
        await officeCall((done) => item.internetHeaders.removeAsync([trackingHeader, planHeader], done));
        tracked = null;
      } else {
        const [to, cc, bcc] = await Promise.all([item.to, item.cc, item.bcc].map((recipients) =>
          officeCall((done) => recipients.getAsync(done))));
        const recipient = to[0]?.emailAddress?.toLowerCase();
        const workDomain = workAddress.split('@')[1];
        const selfTest = rapid || test;
        const allowed = selfTest ? recipient === workAddress : workDomain && recipient?.split('@')[1] === workDomain;
        if (to.length !== 1 || cc.length || bcc.length || !allowed) {
          status.textContent = selfTest ? 'Address this test only to yourself and clear Cc and Bcc.'
            : 'Choose one internal address in To and clear Cc and Bcc.';
          return;
        }
        const field = rapid ? trackingHeader : planHeader;
        const value = rapid ? rapidMarker : test ? minuteTestRef : await freezePlan(Office);
        await officeCall((done) => item.internetHeaders.setAsync({ [field]: value }, done));
        tracked = [field, value];
      }
      render(tracked);
    } catch {
      status.textContent = 'Outlook could not update tracking. Try again.';
    } finally {
      button.disabled = false;
      testButton.disabled = false;
    }
  }
  button.addEventListener('click', () => changeTracking(false));
  testButton.addEventListener('click', () => changeTracking(true));
} catch (error) {
  status.textContent = error.message.startsWith('Compose an email') || error.message.startsWith('This one-minute pilot')
    ? error.message : 'Pester could not load tracking. Reopen the add-in to try again.';
}

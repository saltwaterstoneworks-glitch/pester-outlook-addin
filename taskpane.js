import { geoffreyMailbox, rapidMarker, trackingHeader } from './tracking.js?v=2';
import { themeKey, themes } from './sequence.mjs';
import { keepDraftDefaults } from './settings-store.mjs';

const button = document.querySelector('button');
const status = document.querySelector('[role="status"]');
const rapid = new URLSearchParams(globalThis.location?.search).get('mode') === 'rapid';
const marker = rapid ? rapidMarker : '1';
if (rapid) document.getElementById('settings-link').href = 'settings.html?mode=rapid';

function officeCall(invoke) {
  return new Promise((resolve, reject) => invoke((result) => {
    if (result.status === Office.AsyncResultStatus.Succeeded) {
      resolve(result.value);
    } else {
      reject(new Error(result.error?.message));
    }
  }));
}

function render(tracked) {
  button.textContent = tracked ? 'Remove tracking' : 'Track estimate';
  status.textContent = tracked ? 'Marked. Pester follows up after you send to an approved test recipient.' : '';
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
  const headers = await officeCall((done) => item.internetHeaders.getAsync([trackingHeader], done));
  let tracked = Object.entries(headers ?? {}).some(([name, value]) => name.toLowerCase() === trackingHeader && value === marker);
  render(tracked);
  button.disabled = false;

  button.addEventListener('click', async () => {
    button.disabled = true;
    try {
      if (tracked) {
        await officeCall((done) => item.internetHeaders.removeAsync([trackingHeader], done));
      } else {
        const [to, cc, bcc] = await Promise.all([item.to, item.cc, item.bcc].map((recipients) =>
          officeCall((done) => recipients.getAsync(done))));
        const recipient = to[0]?.emailAddress?.toLowerCase();
        const workDomain = workAddress.split('@')[1];
        const allowed = rapid ? recipient === geoffreyMailbox : workDomain && recipient?.split('@')[1] === workDomain;
        if (to.length !== 1 || cc.length || bcc.length || !allowed) {
          status.textContent = rapid ? 'Address this test only to yourself and clear Cc and Bcc.'
            : 'Choose one internal address in To and clear Cc and Bcc.';
          return;
        }
        if (!rapid) await keepDraftDefaults(Office);
        await officeCall((done) => item.internetHeaders.setAsync({ [trackingHeader]: marker }, done));
      }
      tracked = !tracked;
      render(tracked);
    } catch {
      status.textContent = 'Outlook could not update tracking. Try again.';
    } finally {
      button.disabled = false;
    }
  });
} catch (error) {
  status.textContent = error.message.startsWith('Compose an email') || error.message.startsWith('This one-minute pilot')
    ? error.message : 'Pester could not load tracking. Reopen the add-in to try again.';
}

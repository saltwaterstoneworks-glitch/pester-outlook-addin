import { trackingHeader } from './tracking.js';

const button = document.querySelector('button');
const status = document.querySelector('[role="status"]');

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
  const mailbox = Office.context.mailbox;
  const item = mailbox?.item;
  if (host !== Office.HostType.Outlook || !item?.internetHeaders) {
    throw new Error('Compose an email in a supported version of Outlook to use Pester.');
  }
  const headers = await officeCall((done) => item.internetHeaders.getAsync([trackingHeader], done));
  let tracked = Object.entries(headers ?? {}).some(([name, value]) => name.toLowerCase() === trackingHeader && value === '1');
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
        const workDomain = mailbox.userProfile.emailAddress.toLowerCase().split('@')[1];
        const recipientDomain = to[0]?.emailAddress?.toLowerCase().split('@')[1];
        if (to.length !== 1 || cc.length || bcc.length || !workDomain || workDomain !== recipientDomain) {
          status.textContent = 'Choose one internal address in To and clear Cc and Bcc.';
          return;
        }
        await officeCall((done) => item.internetHeaders.setAsync({ [trackingHeader]: '1' }, done));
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
  status.textContent = error.message.startsWith('Compose an email')
    ? error.message : 'Pester could not load tracking. Reopen the add-in to try again.';
}

import { defaultPlan, defaultsKey, draftKey, themeKey, themes, validatePlan } from './sequence.mjs';

function readSettings(get) {
  const defaults = get(defaultsKey);
  const draft = get(draftKey);
  const theme = get(themeKey);
  return {
    defaults: defaults == null ? defaultPlan() : validatePlan(defaults),
    draft: draft == null ? null : validatePlan(draft),
    theme: themes.includes(theme) ? theme : 'blue',
  };
}

// The downloadable preview never creates an Outlook context or calls a mailbox API.
export function previewStore(storage) {
  const prefix = 'pester.preview.';
  const memory = new Map();
  let persistent = false;
  try {
    storage.setItem(prefix + 'probe', '1');
    storage.removeItem(prefix + 'probe');
    persistent = true;
  } catch { /* A sandboxed preview can still be used for this session. */ }
  function get(key) {
    const value = persistent ? storage.getItem(prefix + key) : memory.get(key);
    return value == null ? null : JSON.parse(value);
  }
  function put(key, value) {
    const json = JSON.stringify(value);
    if (persistent) storage.setItem(prefix + key, json);
    else memory.set(key, json);
  }
  return {
    preview: true, persistent,
    load: () => readSettings(get),
    saveDefaults: plan => put(defaultsKey, validatePlan(plan)),
    saveDraft: plan => put(draftKey, validatePlan(plan)),
    saveTheme: theme => put(themeKey, theme),
  };
}

function officeCall(office, invoke) {
  return new Promise((resolve, reject) => invoke(result => {
    if (result.status === office.AsyncResultStatus.Succeeded) resolve(result.value);
    else reject(new Error(result.error?.message || 'Outlook could not save this change.'));
  }));
}

export function outlookStore(office) {
  const roaming = office.context.roamingSettings;
  const item = office.context.mailbox?.item;
  if (!roaming || !item?.loadCustomPropertiesAsync || !item.saveAsync) {
    throw new Error('Open Pester while composing an estimate in Outlook.');
  }
  const run = fn => officeCall(office, fn);
  async function settingsForDraft() {
    return run(done => item.loadCustomPropertiesAsync(done));
  }
  async function putRoaming(key, value) {
    const previous = roaming.get(key);
    roaming.set(key, value);
    try {
      await run(done => roaming.saveAsync(done));
    } catch (error) {
      if (previous == null) roaming.remove(key);
      else roaming.set(key, previous);
      throw error;
    }
  }
  return {
    preview: false, persistent: true,
    async load() {
      const props = await settingsForDraft();
      return readSettings(key => key === draftKey ? props.get(key) : roaming.get(key));
    },
    saveDefaults: plan => putRoaming(defaultsKey, validatePlan(plan)),
    saveTheme: theme => putRoaming(themeKey, theme),
    async saveDraft(plan) {
      validatePlan(plan);
      const props = await settingsForDraft();
      props.set(draftKey, plan);
      await run(done => props.saveAsync(done));
      await run(done => item.saveAsync(done));
    },
  };
}

// Freeze user-defined defaults when marking a new estimate. An explicit draft edit wins.
// The rapid pilot and mailboxes with no saved defaults keep the original tracking path.
export async function keepDraftDefaults(office) {
  if (office.context.roamingSettings?.get(defaultsKey) == null) return;
  const store = outlookStore(office);
  const settings = await store.load();
  if (!settings.draft) await store.saveDraft(settings.defaults);
}

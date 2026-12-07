import { defaultPlan, defaultsKey, draftKey, minuteTestRef, planHeader, planId, themeKey, themes, validatePlan } from './sequence.mjs?v=6';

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
  const prefix = 'pester.draft.' + (office.context.mailbox.userProfile?.emailAddress ?? '').toLowerCase() + '.';
  async function load() {
    const props = await settingsForDraft();
    const stored = props.get(draftKey);
    const ref = stored?.planId;
    const settings = readSettings(key => key === draftKey ? (ref ? null : stored) : roaming.get(key));
    if (!ref) return settings;
    if (!/^[a-f0-9]{64}$/.test(ref)) throw new Error('This draft has an invalid plan reference.');
    let candidate;
    try { candidate = JSON.parse(globalThis.localStorage?.getItem(prefix + ref) || 'null'); } catch { /* Use mailbox defaults if they match. */ }
    for (const plan of [candidate, settings.defaults]) {
      if (plan && await planId(plan) === ref) return { ...settings, draft: validatePlan(plan) };
    }
    return { ...settings, missingDraft: ref };
  }
  async function saveDraft(input) {
    const plan = validatePlan(input);
    const ref = await planId(plan);
    let value = plan;
    if (JSON.stringify({ [draftKey]: plan }).length > 2400) {
      try {
        globalThis.localStorage.setItem(prefix + ref, JSON.stringify(plan));
      } catch {
        const defaults = roaming.get(defaultsKey) ?? defaultPlan();
        if (await planId(defaults) !== ref) throw new Error('Allow local storage for this long draft override, or save it as your defaults first.');
      }
      value = { planId: ref };
    }
    const props = await settingsForDraft();
    const headers = item.internetHeaders;
    const existing = headers ? await run(done => headers.getAsync([planHeader], done)) : {};
    const currentMark = Object.entries(existing ?? {}).find(([name]) => name.toLowerCase() === planHeader)?.[1];
    const marked = Boolean(currentMark) && currentMark !== minuteTestRef;
    if (marked) await run(done => headers.removeAsync([planHeader], done));
    try {
      props.set(draftKey, value);
      await run(done => props.saveAsync(done));
      await run(done => item.saveAsync(done));
      if (marked) await run(done => headers.setAsync({ [planHeader]: ref }, done));
    } catch (error) {
      if (marked) throw new Error('Tracking was paused. Save the settings, then mark this estimate again.');
      throw error;
    }
    return ref;
  }
  return {
    preview: false, persistent: true, load, saveDraft,
    saveDefaults: plan => putRoaming(defaultsKey, validatePlan(plan)),
    saveTheme: theme => putRoaming(themeKey, theme),
  };
}

// A sent message carries only the identifier for a private plan on the work PC.
export async function freezePlan(office) {
  const store = outlookStore(office);
  const settings = await store.load();
  if (settings.missingDraft) return settings.missingDraft;
  if (settings.draft) return planId(settings.draft);
  return store.saveDraft(settings.defaults);
}

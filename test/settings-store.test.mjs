import test from 'node:test';
import assert from 'node:assert/strict';
import { defaultPlan, defaultsKey, draftKey, themeKey } from '../sequence.mjs';
import { keepDraftDefaults, outlookStore, previewStore } from '../settings-store.mjs';

function officeFixture() {
  const settings = new Map();
  const properties = new Map();
  const ok = done => done({ status: 'ok' });
  const read = (map, key) => structuredClone(map.get(key));
  const bag = map => ({
    get: key => read(map, key), set: (key, value) => map.set(key, structuredClone(value)),
    remove: key => map.delete(key), saveAsync: ok,
  });
  const roaming = bag(settings);
  const props = bag(properties);
  const item = {
    loadCustomPropertiesAsync: done => done({ status: 'ok', value: props }),
    saveAsync: ok,
  };
  const office = { AsyncResultStatus: { Succeeded: 'ok' }, context: { roamingSettings: roaming, mailbox: { item } } };
  return { office, settings, properties, roaming, item };
}

test('an old draft starts with defaults, a draft override and theme are independent of defaults', async () => {
  const f = officeFixture();
  const store = outlookStore(f.office);
  assert.deepEqual(await store.load(), { defaults: defaultPlan(), draft: null, theme: 'blue' });
  const myPlan = { ...defaultPlan(), intervalDays: 5, end: { days: 60 } };
  const draftPlan = { ...myPlan, intervalDays: 2, end: { date: '2027-03-01' } };
  draftPlan.emails = [{ subject: 'New estimate', body: 'A one-off message.' }];
  await store.saveDefaults(myPlan);
  await store.saveDraft(draftPlan);
  await store.saveTheme('forest');
  assert.deepEqual(f.settings.get(defaultsKey), myPlan);
  assert.equal(f.settings.get(themeKey), 'forest');
  assert.deepEqual(f.properties.get(draftKey), draftPlan);
  assert.deepEqual((await outlookStore(f.office).load()).draft, draftPlan);
  assert.equal(f.settings.has(draftKey), false);
  assert.equal(f.properties.has(themeKey), false);
});

test('failed roaming save rolls back the in-memory preference', async () => {
  const f = officeFixture();
  const store = outlookStore(f.office);
  await store.saveTheme('forest');
  f.roaming.saveAsync = done => done({ status: 'failed', error: { message: 'Offline' } });
  await assert.rejects(store.saveTheme('plum'), /Offline/);
  await assert.rejects(store.saveDefaults(defaultPlan()), /Offline/);
  assert.equal(f.settings.get(themeKey), 'forest');
  assert.equal(f.settings.has(defaultsKey), false);
});

test('marking an estimate freezes its defaults once and preserves explicit overrides', async () => {
  const f = officeFixture();
  const store = outlookStore(f.office);
  await keepDraftDefaults(f.office);
  assert.equal(f.properties.size, 0);
  const original = { ...defaultPlan(), intervalDays: 6 };
  await store.saveDefaults(original);
  await keepDraftDefaults(f.office);
  await store.saveDefaults({ ...defaultPlan(), intervalDays: 9 });
  await keepDraftDefaults(f.office);
  assert.deepEqual(f.properties.get(draftKey), original);
  const override = { ...original, intervalDays: 8 };
  await store.saveDraft(override);
  await keepDraftDefaults(f.office);
  assert.deepEqual(f.properties.get(draftKey), override);
});

test('a failed draft save is surfaced and may be retried without creating additional records', async () => {
  const f = officeFixture();
  const store = outlookStore(f.office);
  f.item.saveAsync = done => done({ status: 'failed', error: { message: 'Try again' } });
  await assert.rejects(store.saveDraft(defaultPlan()), /Try again/);
  f.item.saveAsync = done => done({ status: 'ok' });
  await store.saveDraft(defaultPlan());
  assert.equal(f.properties.size, 1);
});

test('no browser storage still permits an isolated sample session', async () => {
  const sample = previewStore(null);
  assert.equal(sample.persistent, false);
  sample.saveDefaults({ ...defaultPlan(), intervalDays: 7 });
  sample.saveDraft({ ...defaultPlan(), intervalDays: 4 });
  sample.saveTheme('midnight');
  assert.equal(sample.load().defaults.intervalDays, 7);
  assert.equal(sample.load().draft.intervalDays, 4);
  assert.equal(sample.load().theme, 'midnight');
  assert.equal(previewStore(null).load().draft, null);
});

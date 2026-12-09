const test = require('node:test');
const assert = require('node:assert/strict');
const {resolveIssue, mount} = require('../assets/quiz-weekend.js');
const BASE = 'https://pezperry.github.io/equity-blog/front-page.html';

function manifest(friday = '2026-12-11', release = '2026-12-12T08:00:00Z', until = '2026-12-14T00:00:00Z') {
  return {schema_version: 1, issue: {
    id: `week-${friday}`, status: 'published', title: 'The week in markets', summary: 'Explore what happened and why.',
    week_ending: friday, release_at: release, feature_until: until, question_count: 10,
    quiz_url: `https://equityandmarketsinsight.com/KnowledgeQuizzes?quiz=week-${friday}`,
    cover: {src: `knowledge-quizzes/media/week-${friday}/cover.webp`, alt: 'An editorial illustration of the week’s themes.'}
  }};
}
function resolve(data, now) { return resolveIssue(data, new Date(now), BASE); }

test('Friday and Saturday before release keep weather; 08:00 opens; Monday closes', () => {
  const data = manifest();
  assert.equal(resolve(data, '2026-12-11T18:00:00Z'), null);
  assert.equal(resolve(data, '2026-12-12T07:59:59Z'), null);
  assert.equal(resolve(data, '2026-12-12T08:00:00Z').id, 'week-2026-12-11');
  assert.ok(resolve(data, '2026-12-13T23:59:59Z'));
  assert.equal(resolve(data, '2026-12-14T00:00:00Z'), null);
});

test('London daylight-saving start and end use local release and Monday boundaries', () => {
  const spring = manifest('2027-03-26', '2027-03-27T08:00:00Z', '2027-03-28T23:00:00Z');
  assert.ok(resolve(spring, '2027-03-28T22:59:59Z'));
  assert.equal(resolve(spring, '2027-03-28T23:00:00Z'), null);
  const autumn = manifest('2027-10-29', '2027-10-30T07:00:00Z', '2027-11-01T00:00:00Z');
  assert.equal(resolve(autumn, '2027-10-30T06:59:59Z'), null);
  assert.ok(resolve(autumn, '2027-10-30T07:00:00Z'));
  assert.ok(resolve(autumn, '2027-10-31T23:59:59Z'));
  assert.equal(resolve(autumn, '2027-11-01T00:00:00Z'), null);
});

test('missing, stale, future, unpublished and malformed issue cannot replace weather', () => {
  const now = '2026-12-12T09:00:00Z';
  for (const data of [null, {}, {schema_version: 1, issue: null}, manifest('2026-12-04', '2026-12-05T08:00:00Z', '2026-12-07T00:00:00Z'), manifest('2026-12-18', '2026-12-19T08:00:00Z', '2026-12-21T00:00:00Z')]) {
    assert.equal(resolve(data, now), null);
  }
  const mutations = [
    d => {d.schema_version = 2;}, d => {d.issue.status = 'ready';}, d => {d.issue.question_count = 0;}, d => {d.issue.question_count = 9;},
    d => {d.issue.release_at = '2026-12-12T08:00:00';}, d => {d.issue.feature_until = '2026-12-21T00:00:00Z';},
    d => {d.issue.release_at = '2026-12-12T07:00:00Z';}, d => {d.issue.cover.alt = '';},
    d => {d.issue.quiz_url = 'https://example.com/KnowledgeQuizzes?quiz=week-2026-12-11';},
    d => {d.issue.quiz_url += '&quiz=week-2026-12-04';}, d => {d.issue.cover.src = 'javascript:alert(1)';},
    d => {d.issue.cover.src = 'https://example.com/cover.png';}, d => {d.issue.cover.src = '../outside.png';}
  ];
  for (const mutate of mutations) {const data = manifest(); mutate(data); assert.equal(resolve(data, now), null);}
});

function browser() {
  let clock = '2026-12-12T09:00:00Z', data = manifest(), fails = false, calls = [], syncs = 0;
  const elements = Object.fromEntries(['weekly-quiz','weather','wq-cover','weekend-section-link','wq-link','wq-title','wq-summary','wq-meta'].map(id => [id, {hidden: id === 'weekly-quiz', textContent: '', naturalWidth: 1200}]));
  const listeners = {};
  const win = {
    document: {baseURI: BASE, hidden: false, getElementById: id => elements[id], addEventListener: (name, fn) => {listeners[name] = fn;}, removeEventListener: name => {delete listeners[name];}},
    Date: class extends Date {constructor(...args) {super(...(args.length ? args : [clock]));}},
    fetch: async (url, options) => {calls.push({url, options}); if (fails) throw new Error('offline'); return {ok: true, json: async () => data};},
    setInterval: fn => {listeners.tick = fn; return 1;}, clearInterval: () => {}, wxSync: () => {syncs++;}
  };
  return {win, elements, listeners, calls, setTime: value => {clock = value;}, setData: value => {data = value;}, fail: () => {fails = true;}, syncs: () => syncs};
}

test('art must load before weather hides; text and link are set without HTML injection', async () => {
  const b = browser(), data = manifest(); data.issue.title = '<em>Not markup</em>'; data.issue.cover.alt = 'A'.repeat(600); b.setData(data);
  const controller = mount(b.win); await controller.refresh();
  assert.equal(b.elements.weather.hidden, false);
  assert.equal(b.elements['weekly-quiz'].hidden, true);
  b.elements['wq-cover'].onload();
  assert.equal(b.elements.weather.hidden, true);
  assert.equal(b.elements['weekly-quiz'].hidden, false);
  assert.equal(b.elements['wq-title'].textContent, '<em>Not markup</em>');
  assert.equal(b.elements['wq-cover'].alt, data.issue.cover.alt);
  assert.equal(b.elements['wq-link'].href, data.issue.quiz_url);
  assert.match(b.elements['wq-cover'].src, /issue=week-2026-12-11/);
  assert.ok(b.calls.every(c => new URL(c.url).searchParams.has('t') && c.options.cache === 'no-store' && c.options.credentials === 'omit'));
  assert.ok(b.syncs() > 0);
  controller.stop();
});

test('broken image and failed manifest keep weather, without a stale weekly headline', async () => {
  const b = browser(), controller = mount(b.win); await controller.refresh();
  b.elements['wq-cover'].onerror();
  assert.equal(b.elements.weather.hidden, false);
  assert.equal(b.elements['weekly-quiz'].hidden, true);
  await controller.refresh(); b.elements['wq-cover'].onload();
  assert.equal(b.elements.weather.hidden, true);
  b.fail(); await controller.refresh();
  assert.equal(b.elements.weather.hidden, false);
  assert.equal(b.elements['weekly-quiz'].hidden, true);
  controller.stop();
});

test('open tab switches at release and restores weather at London Monday; delayed image cannot reopen it', async () => {
  const b = browser(); b.setTime('2026-12-12T07:59:59Z');
  const controller = mount(b.win); await controller.refresh();
  assert.equal(b.elements.weather.hidden, false);
  b.setTime('2026-12-12T08:00:00Z'); await controller.refresh();
  const delayedImage = b.elements['wq-cover'].onload;
  delayedImage(); assert.equal(b.elements.weather.hidden, true);
  b.setTime('2026-12-14T00:00:00Z'); await controller.refresh();
  assert.equal(b.elements.weather.hidden, false);
  assert.equal(b.elements['weekend-section-link'].textContent, "Today's Weather");
  delayedImage(); assert.equal(b.elements.weather.hidden, false);
  controller.stop();
});

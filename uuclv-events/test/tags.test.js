'use strict';
const test = require('node:test');
const assert = require('node:assert/strict');
const { loadAppsScript } = require('./load-apps-script');

const gs = loadAppsScript();
const arr = function (x) { return JSON.parse(JSON.stringify(x)); };

test('tagsFromAdvertiseAnswer_ maps checkbox answers to tags in canonical order', function () {
  assert.deepEqual(arr(gs.tagsFromAdvertiseAnswer_('Social media (Facebook and Instagram), Friday Flash (email newsletter)')),
    ['flash', 'social']);
  assert.deepEqual(arr(gs.tagsFromAdvertiseAnswer_('Sunday service announcements')), ['sunday']);
  assert.deepEqual(arr(gs.tagsFromAdvertiseAnswer_('')), []);
});

test('every form option maps to exactly its own tag', function () {
  gs.get('ADVERTISE_TAGS_').forEach(function (t) {
    assert.deepEqual(arr(gs.tagsFromAdvertiseAnswer_(t.option)), [t.tag], t.option);
    assert.ok(t.option.indexOf(',') === -1, 'option text must not contain commas: ' + t.option);
  });
});

test('appendTags_ puts tags on their own final line', function () {
  assert.equal(gs.appendTags_('Potluck in the Social Hall.\n', ['flash', 'sunday']),
    'Potluck in the Social Hall.\n\n#flash #sunday');
  assert.equal(gs.appendTags_('No tags', []), 'No tags');
  assert.equal(gs.appendTags_('', ['social']), '#social');
});

test('parseHashtags_ round-trips appendTags_', function () {
  const parsed = gs.parseHashtags_(gs.appendTags_('Potluck.\nBring a dish!', ['social', 'flash']));
  assert.deepEqual(arr(parsed), { tags: ['flash', 'social'], unknown: [], text: 'Potluck.\nBring a dish!' });
});

test('parseHashtags_ is case-insensitive, finds tags mid-text, and dedupes', function () {
  const parsed = gs.parseHashtags_('Join us #Sunday for coffee. (#flash) #FLASH');
  assert.deepEqual(arr(parsed.tags), ['flash', 'sunday']);
  assert.equal(parsed.text, 'Join us for coffee. ()');
});

test('parseHashtags_ leaves unknown hashtags in place and reports them', function () {
  const parsed = gs.parseHashtags_('Game night #flsh #social');
  assert.deepEqual(arr(parsed), { tags: ['social'], unknown: ['#flsh'], text: 'Game night #flsh' });
});

test('parseHashtags_ ignores things that are not hashtags', function () {
  const parsed = gs.parseHashtags_('Room #2 at https://example.org/page#flash and email a#social');
  assert.deepEqual(arr(parsed.tags), []);
  assert.deepEqual(arr(parsed.unknown), []);
});

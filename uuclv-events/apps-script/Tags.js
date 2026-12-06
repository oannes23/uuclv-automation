/**
 * Advertising tags (PLAN.md D13).
 *
 * Where an event is advertised is stored as hashtags in the calendar event's
 * description, so the admin can change it in Google Calendar:
 *
 *   #flash   Friday Flash email newsletter
 *   #sunday  announcements at the end of the Sunday service
 *   #social  social media (Facebook, Instagram)
 *
 * On approval the script appends the tags for the submitter's answers. When
 * the website cache is rebuilt, the tags are read to route events to the
 * Flash / Worship / Socials views, then removed from the text the website
 * shows. Any other hashtag is left in place and reported, since it's
 * probably a typo of a real tag.
 */

const ADVERTISE_TAGS_ = [
  { tag: 'flash', keyword: 'friday flash', option: 'Friday Flash (email newsletter)' },
  { tag: 'sunday', keyword: 'sunday', option: 'Sunday service announcements' },
  { tag: 'social', keyword: 'social', option: 'Social media (Facebook and Instagram)' },
];

/** The form's "where should we advertise" answer -> ['flash', 'social'], in canonical order. */
function tagsFromAdvertiseAnswer_(answer) {
  const s = String(answer || '').toLowerCase();
  return ADVERTISE_TAGS_
    .filter(function (t) { return s.indexOf(t.keyword) !== -1; })
    .map(function (t) { return t.tag; });
}

/** Description with tags appended on their own final line. */
function appendTags_(description, tags) {
  const text = String(description || '').replace(/\s+$/, '');
  if (!tags.length) return text;
  const line = tags.map(function (t) { return '#' + t; }).join(' ');
  return text ? text + '\n\n' + line : line;
}

/**
 * Read hashtags out of a calendar event description.
 * Returns { tags, unknown, text }: known tags in canonical order, other
 * hashtags as written, and the description with the known tags removed.
 */
function parseHashtags_(description) {
  const known = {};
  ADVERTISE_TAGS_.forEach(function (t) { known[t.tag] = true; });
  const found = {};
  const unknown = [];
  const pattern = /(^|[\s(,;])#([A-Za-z][\w-]*)/g;

  const text = String(description || '').replace(pattern, function (match, lead, word) {
    const tag = word.toLowerCase();
    if (known[tag]) { found[tag] = true; return lead; }
    if (unknown.indexOf('#' + word) === -1) unknown.push('#' + word);
    return match;
  });

  return {
    tags: ADVERTISE_TAGS_.filter(function (t) { return found[t.tag]; }).map(function (t) { return t.tag; }),
    unknown: unknown,
    // Removing a mid-sentence tag leaves a double space; collapse runs of spaces.
    text: text.replace(/[ \t]{2,}/g, ' ').replace(/[ \t]+$/gm, '').replace(/\n{3,}/g, '\n\n').trim(),
  };
}

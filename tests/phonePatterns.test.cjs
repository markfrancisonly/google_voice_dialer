const test = require('node:test');
const assert = require('node:assert/strict');

require('../Phone Number Linkifier Chrome Extension/phonePatterns.js');
const { findPhoneMatches, mergeSettings, PATTERN_DEFINITIONS } = globalThis.PhonePatternSettings;
const modes = ['strict', 'recommended', 'promiscuous'];

test('each US / Canada mode includes all formats accepted by the preceding mode', () => {
  // The first mode that should recognize each complete number.
  const examples = [
    ['strict', '(650) 618-1499', '6506181499'],
    ['strict', '650‑618‑1499', '6506181499'],
    ['strict', '650.618.1499', '6506181499'],
    ['strict', '650  618  1499', '6506181499'],
    ['strict', '+1 (650)   618-1499', '+16506181499'],
    ['recommended', '6506181499', '6506181499'],
    ['recommended', '+16506181499', '+16506181499'],
    ['recommended', '(650)618-1499', '6506181499'],
    ['recommended', '650.618-1499', '6506181499'],
    ['recommended', '650 618-1499', '6506181499'],
    ['recommended', '8006181499', '8006181499'],
    ['promiscuous', '650 / 618 / 1499', '6506181499'],
    ['promiscuous', '650·618·1499', '6506181499'],
    ['promiscuous', '650 -618- 1499', '6506181499'],
    ['promiscuous', '+ 1 650 618 1499', '+16506181499']
  ];

  for (const [firstMode, text, tel] of examples) {
    for (const nanpMode of modes) {
      const expected = modes.indexOf(nanpMode) >= modes.indexOf(firstMode)
        ? [{ patternId: 'nanp', text, tel, start: 0, end: text.length }]
        : [];
      assert.deepEqual(findPhoneMatches(text, { nanpMode }), expected, `${nanpMode} on ${text}`);
    }
  }
});

test('an unrelated slash cannot change how a number is matched', () => {
  for (const prefix of ['Call ', 'Call and/or fax ']) {
    const text = prefix + '650--618--1499.';
    const matches = findPhoneMatches(text, { nanpMode: 'promiscuous' });
    assert.deepEqual(matches.map(match => match.text), ['650--618--1499']);
    assert.equal(matches[0].start, prefix.length);
    assert.equal(matches[0].end, text.length - 1);
  }
});

test('Vanity accepts letters without bypassing a disabled US / Canada setting', () => {
  const text = '8006181499, 1-800-618-1499, 1-800-FLOWERS';
  const matches = findPhoneMatches(text, { nanp: false });
  assert.deepEqual(matches.map(match => [match.patternId, match.text, match.tel]),
    [['vanity', '1-800-FLOWERS', '18003569377']]);
  assert.deepEqual(findPhoneMatches('1-800-FLOWERS', { vanity: false }), []);
});

test('joined search results retain both numbers and the complete vanity label', () => {
  const text = 'Call 1-800-782-83321-800-782-8332 1-800-STATE-FARM (800-782-8332)';
  for (const nanpMode of modes) {
    const matches = findPhoneMatches(text, { nanpMode });
    assert.deepEqual(matches.map(match => [match.patternId, match.text, match.tel]), [
      ['nanp', '1-800-782-8332', '18007828332'],
      ['nanp', '1-800-782-8332', '18007828332'],
      ['vanity', '1-800-STATE-FARM', '18007828332'],
      ['nanp', '800-782-8332', '8007828332']
    ]);
    assert.equal(matches[0].end, matches[1].start);
    for (const match of matches) assert.equal(text.slice(match.start, match.end), match.text);
  }
});

test('adjacent formatted numbers keep distinct destinations and respect disabled patterns', () => {
  const text = '800-782-8332650.555.0102';
  assert.deepEqual(findPhoneMatches(text).map(match => match.tel), ['8007828332', '6505550102']);
  assert.deepEqual(findPhoneMatches(text, { nanp: false }), []);
  assert.deepEqual(findPhoneMatches('1-800-STATE-FARM', { vanity: false }), []);
  assert.equal(findPhoneMatches('+1-888-SUPER-SHOP')[0].tel, '+18887873774');
});

test('a clipped duplicate requires the same area code followed by a dangling dash', () => {
  for (const nanpMode of modes) {
    for (const ending of ['800- ...', '800‑…', '800-']) {
      const text = '1-800-STATE-FARM (800-782-8332' + ending;
      const matches = findPhoneMatches(text, { nanpMode });
      assert.deepEqual(matches.map(match => [match.text, match.tel]), [
        ['1-800-STATE-FARM', '18007828332'],
        ['800-782-8332', '8007828332']
      ]);
      assert.equal(text.slice(matches[1].end), ending);
    }
    for (const ending of ['650- ...', '800', '800-22', '800- west', '8000- ...']) {
      assert.deepEqual(findPhoneMatches('800-782-8332' + ending, { nanpMode }), [], ending);
    }
  }
});

test('rejects substrings of identifiers, long digit strings and overlong candidates', () => {
  const samples = [
    'SKU650-618-1499', '6506181499XYZ', 'ref_8006181499',
    '1-800-FLOWERSXYZ', '800123456789', '+1-800-618-14999',
    'SKU1-800-STATE-FARM', '1-800-STATE-FARM123', '1-800-STATE-FARM-SKU',
    'SKU800-782-8332800-782-8332', '800-782-8332800-782-8332ABC', '80078283328007828332',
    '1-650-618-' + ' '.repeat(69) + '1499'
  ];
  for (const nanpMode of modes) {
    for (const text of samples) {
      assert.deepEqual(findPhoneMatches(text, { nanpMode }), [], `${nanpMode} on ${text}`);
    }
  }
});

test('keeps complete international matches ahead of overlapping domestic matches', () => {
  const text = 'Call +44 650 618 1499, then (650) 618-1499.';
  const matches = findPhoneMatches(text);
  assert.deepEqual(matches.map(match => [match.patternId, text.slice(match.start, match.end), match.tel]), [
    ['international', '+44 650 618 1499', '+446506181499'],
    ['nanp', '(650) 618-1499', '6506181499']
  ]);
});

test('legacy pattern settings and defaults still map to current modes', () => {
  assert.equal(mergeSettings({ nanpMode: 'minimal' }).nanpMode, 'strict');
  for (const nanpMode of ['standard', 'balanced', 'flexible', 'unknown', undefined]) {
    assert.equal(mergeSettings({ nanpMode }).nanpMode, 'recommended');
  }
  assert.equal(mergeSettings({ digitOnly: false, nanpDashes: false }).nanp, false);
  assert.equal(mergeSettings({ localSevenDigit: true }).local, true);
});

test('the original US / Canada popup example works in every matching mode', () => {
  const pattern = PATTERN_DEFINITIONS.find(item => item.id === 'nanp');
  assert.deepEqual(pattern.modes.map(mode => mode.value), modes);
  assert.equal(pattern.example, '(650) 618-1499');
  assert.equal(pattern.description, 'North American numbers with spaces, dots, dashes, parentheses, or digits only.');
  for (const nanpMode of modes) {
    assert.deepEqual(findPhoneMatches(pattern.example, { nanpMode }).map(match => match.tel), ['6506181499']);
  }
});

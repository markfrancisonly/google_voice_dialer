const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

require('../Phone Number Linkifier Chrome Extension/phonePatterns.js');
const { googleVoiceCallUrl } = globalThis.PhonePatternSettings;
const call = 'https://voice.google.com/u/0/calls?a=nc,';

test('tel links and selected text produce the exact same Voice call URL', () => {
  for (const [linkUrl, selectionText, expected] of [
    ['tel:6505550101', 'Call (650) 555-0101', '%2B16505550101'],
    ['TEL:1-650-555-0101;ext=345', '650 / 555 / 0101', '%2B16505550101'],
    ['tel:%2B16505550101?x=999', '1 650‑555‑0101', '%2B16505550101'],
    ['tel:%2B44%2020%207008%203100%3Bext=123', '+44 20 7008 3100', '%2B442070083100'],
    ['tel:18003569377', '1-800-FLOWERS', '%2B18003569377'],
    ['tel:18007828332', '1-800-STATE-FARM', '%2B18007828332'],
    ['tel:1-800-STATE-FARM', '800-STATE-FARM', '%2B18007828332'],
    ['tel:1-800-782-83321-800-782-8332', '(800-782-8332800-782-8332)', '%2B18007828332'],
    ['tel:8007828332', '800-782-8332800- ...', '%2B18007828332'],
    ['tel:555-0101', '555-0101', '5550101']
  ]) {
    assert.equal(googleVoiceCallUrl({ linkUrl }), call + expected, linkUrl);
    assert.equal(googleVoiceCallUrl({ selectionText }), call + expected, selectionText);
  }
});

test('never guesses a destination from a conflicting pair, partial duplicate or identifier', () => {
  for (const text of [
    '800-782-8332650-555-0102', '800-782-8332650- ...', '800-782-8332800',
    '800-782-8332800-22', '1-800-STATE-FARM1', '1-800-FLOWERSXYZ'
  ]) {
    assert.equal(googleVoiceCallUrl({ selectionText: text }), null, text);
    assert.equal(googleVoiceCallUrl({ linkUrl: 'tel:' + text }), null, text);
  }
});

test('rejects malformed or ambiguous input without sending unrelated text to Voice', () => {
  for (const linkUrl of ['https://example.org/6505550101', 'tel:', 'tel:123', 'tel:%XX', 'tel:+1+6505550101']) {
    assert.equal(googleVoiceCallUrl({ linkUrl }), null, linkUrl);
  }
  for (const selectionText of ['invoice 6505550101', '6505550101 or 6505550102', '6505550101 6505550102']) {
    assert.equal(googleVoiceCallUrl({ selectionText }), null, selectionText);
  }
});

function loadBackground(callProvider = 'voice') {
  const handlers = {};
  const menu = {};
  const opened = [];
  const settings = { ...PhonePatternSettings, loadSettings: async () => ({ callProvider }) };
  const event = name => ({
    addListener(fn) { handlers[name] = fn; },
    removeListener(fn) {
      assert.equal(handlers[name], fn);
      delete handlers[name];
    }
  });
  const chrome = {
    contextMenus: {
      removeAll(done) { done(); },
      create(options) { Object.assign(menu, options); },
      update(id, changes, done) {
        assert.equal(id, menu.id);
        Object.assign(menu, changes);
        done();
      },
      onClicked: event('click'),
      onShown: event('shown')
    },
    runtime: {
      onMessage: event('message'),
      onInstalled: event('installed'),
      onStartup: event('startup')
    },
    scripting: {
      async executeScript({ target, func, args }) {
        const window = {
          location: { assign(url) { opened.push(['native', target.tabId, url]); } }
        };
        vm.runInNewContext('(' + func.toString() + ')(args[0])', { window, args });
      }
    },
    tabs: {
      onActivated: event('activated'),
      async sendMessage(id, message, options) {
        opened.push([id, options.frameId, message.type, message.url]);
        return true;
      },
      async create({ url }) { opened.push(['tab', url]); }
    }
  };
  const file = path.join(__dirname, '../Phone Number Linkifier Chrome Extension/background.js');
  vm.runInNewContext(fs.readFileSync(file, 'utf8'), {
    chrome, importScripts() {}, PhonePatternSettings: settings,
    setTimeout(fn) { handlers.timeout = fn; return fn; },
    clearTimeout(fn) { assert.equal(fn, handlers.timeout); delete handlers.timeout; }
  });
  assert.equal(menu.id, undefined, 'a worker wake must not remove the visible menu');
  handlers.installed();
  assert.equal(menu.id, 'callPhone');
  return { handlers, chrome, menu, opened };
}

test('right-click previews the tel destination and retains Chrome’s selection placeholder', async () => {
  const { handlers, menu, opened } = loadBackground();
  const preview = (linkUrl, selectionText = '') =>
    handlers.message({ type: 'phoneLinkifierContextMenu', linkUrl, selectionText });
  for (const [linkUrl, title] of [
    ['TEL:%2B16505550101;ext=789', "Call '(650) 555-0101'"],
    ['tel:800-782-8332', "Call '(800) 782-8332'"],
    ['tel:1-800-STATE-FARM', "Call '(800) 782-8332'"],
    ['tel:%2B442070083100?foo=99', "Call '+442070083100'"],
    ['tel:555-0101', "Call '5550101'"],
    ['tel:%XX', 'Call link phone number']
  ]) {
    preview(linkUrl);
    assert.equal(menu.visible, true);
    assert.equal(menu.title, title);
  }
  handlers.shown({ linkUrl: 'tel:6505550101' });
  assert.equal(menu.title, "Call '(650) 555-0101'");
  preview('tel:6505550101', '800-782-8332');
  assert.equal(menu.title, "Call '%s'");
  assert.equal(handlers.timeout, undefined);
  preview('https://example.org/');
  assert.equal(menu.visible, false);
  preview('tel:6505550101');
  handlers.activated();
  assert.equal(menu.title, 'Call link phone number');
  preview('tel:6505550102');
  handlers.timeout();
  assert.equal(menu.title, 'Call link phone number');
  assert.equal(handlers.activated, undefined);
  preview('tel:6505550103');
  assert.deepEqual(opened, []);
  await handlers.click({ menuItemId: 'callPhone', linkUrl: 'tel:6505550104' }, { id: 23 });
  assert.equal(opened[0][3], call + '%2B16505550104', 'dial from the actual click, never a cached title');
});

test('right-click Call delegates to the top frame and falls back for unavailable tabs', async () => {
  const { handlers: { click, startup }, chrome, menu, opened } = loadBackground();
  menu.visible = true;
  startup();
  assert.equal(menu.visible, false);
  const info = { menuItemId: 'callPhone', linkUrl: 'tel:6505550101' };
  await click(info, { id: 23 });
  await click({ ...info, selectionText: '650-555-0102' }, { id: 23 });
  chrome.tabs.sendMessage = async () => false;
  await click(info, { id: 23 });
  chrome.tabs.sendMessage = async () => { throw new Error('restricted page'); };
  await click(info, { id: 23 });
  assert.deepEqual(opened, [
    [23, 0, 'phoneLinkifierOpenVoice', call + '%2B16505550101'],
    [23, 0, 'phoneLinkifierOpenVoice', call + '%2B16505550102'],
    ['tab', call + '%2B16505550101'],
    ['tab', call + '%2B16505550101']
  ]);
});

test('only the two supported dialers are selectable, including after an upgrade', () => {
  const { CALL_PROVIDERS, mergeSettings } = PhonePatternSettings;
  assert.deepEqual(CALL_PROVIDERS, { default: 'Default dialer', voice: 'Google Voice' });
  assert.equal(mergeSettings().callProvider, 'default');
  assert.equal(mergeSettings({ openInVoice: false }).callProvider, 'default');
  assert.equal(mergeSettings({ openInVoice: true }).callProvider, 'voice');
  assert.equal(mergeSettings({ callProvider: 'voice', openInVoice: false }).callProvider, 'voice');
  for (const callProvider of ['teams', 'zoom', 'webex', 'toString', null]) {
    assert.equal(mergeSettings({ callProvider, openInVoice: true }).callProvider, 'default');
  }
});

test('right-click Call sends both selection and link numbers to the default dialer', async () => {
  const { handlers, opened } = loadBackground('default');
  for (const info of [{ selectionText: '(650) 555-0101' }, { linkUrl: 'tel:%2B16505550101;ext=23' }]) {
    await handlers.click({ menuItemId: 'callPhone', ...info }, { id: 23 });
  }
  assert.deepEqual(opened, [
    ['native', 23, 'tel:+16505550101'],
    ['native', 23, 'tel:+16505550101']
  ]);
});

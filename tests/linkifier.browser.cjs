// Run separately with Playwright and its full Chromium browser installed.
// The profile is temporary. All HTTP(S) requests are fulfilled in memory.
const { test } = require('node:test');
const assert = require('node:assert/strict');
const path = require('node:path');
const { chromium } = require('playwright');

async function openFixture(t, fixtureURL, body, settings) {
  const extension = path.resolve(__dirname, '../Phone Number Linkifier Chrome Extension');
  const context = await chromium.launchPersistentContext('', {
    channel: 'chromium', headless: true, ignoreDefaultArgs: ['--disable-popup-blocking'],
    args: ['--disable-extensions-except=' + extension, '--load-extension=' + extension]
  });
  t.after(() => context.close());
  context.setDefaultTimeout(5000);
  const destinations = [];
  await context.route(/^https?:/, route => {
    const url = new URL(route.request().url());
    if (url.hostname === 'voice.google.com') {
      destinations.push(url.href);
      return route.fulfill({ contentType: 'text/html', body: 'Mock Voice' });
    }
    if (route.request().url() !== fixtureURL) return route.abort();
    return route.fulfill({ contentType: 'text/html', body });
  });
  const worker = context.serviceWorkers()[0] || await context.waitForEvent('serviceworker');
  if (settings) {
    await worker.evaluate(phonePatternSettings => chrome.storage.sync.set({ phonePatternSettings }), settings);
  }
  const page = context.pages()[0];
  await page.goto(fixtureURL);
  return { context, worker, page, destinations };
}

test('unpacked Linkifier handles Gmail links, dynamic messages and live mode changes', async (t) => {
  const { context, worker, page, destinations } = await openFixture(t, 'https://mail.google.com/mail/u/0/', `
      <a id="existing" href="TEL:%2B16505550101;ext=789" target="_blank"><b>Call</b></a>
      <div id="noise"></div><div id="new"></div>
      <div id="editable" contenteditable>650-555-0104</div><p hidden>650-555-0105</p>
      <a id="original" href="/contact"><b>650-555-0106</b></a>
      <p id="mixed">650.555-0107</p>
      <p id="split"><span>650</span> / <b>555</b> / <em>0108</em></p>
      <script>
        document.querySelector('#noise').innerHTML = '<div>ordinary text</div>'.repeat(15000);
        window.passedThrough = 0;
        document.addEventListener('click', event => {
          event.preventDefault();
          window.passedThrough++;
        });
      </script>`);
  await page.waitForSelector('#mixed a');
  assert.equal(await page.locator('#editable a, p[hidden] a, #split a').count(), 0);
  await page.evaluate(() => {
    const box = document.querySelector('#new');
    box.innerHTML = '<div>Call (650) 555-0102 for details.</div>';
    box.firstChild.append(' Updated.');
  });
  await page.waitForSelector('#new a');
  assert.deepEqual(await page.locator('#new a').evaluateAll(links => links.map(a => a.href)), ['tel:6505550102']);
  for (const selector of ['#existing b', '#new a']) {
    const popup = context.waitForEvent('page');
    await page.locator(selector).click();
    const voice = await popup;
    await voice.waitForLoadState();
    assert.equal(await voice.evaluate(() => window.opener), null);
    await voice.close();
  }
  assert.deepEqual(destinations, [
    'https://voice.google.com/u/0/calls?a=nc,%2B16505550101',
    'https://voice.google.com/u/0/calls?a=nc,%2B16505550102'
  ]);
  assert.equal(await page.evaluate(() => window.passedThrough), 0);
  await page.locator('#existing b').click({ modifiers: ['Control'] });
  await page.locator('#existing b').evaluate(el => el.click());
  assert.equal(await page.evaluate(() => window.passedThrough), 2);

  const popup = await context.newPage();
  await popup.goto(new URL('popup.html', worker.url()).href);
  const mode = popup.locator('select[name=nanpMode]');
  await mode.selectOption('promiscuous');
  await page.waitForSelector('#split a[href="tel:6505550108"]');
  assert.equal(await page.locator('#original').getAttribute('href'), 'tel:6505550106');
  await mode.selectOption('strict');
  await page.waitForSelector('#new a');
  await page.waitForSelector('#mixed a, #split a', { state: 'detached' });
  assert.equal(await page.locator('#original').getAttribute('href'), '/contact');
  assert.equal(await page.locator('#original b').textContent(), '650-555-0106');
  assert.equal(await page.locator('#split').textContent(), '650 / 555 / 0108');
  await popup.locator('#open-in-voice').uncheck();
  await popup.waitForFunction(async () => (await chrome.storage.sync.get('phonePatternSettings')).phonePatternSettings.openInVoice === false);
  await page.locator('#existing b').click();
  assert.equal(await page.evaluate(() => window.passedThrough), 3);
  assert.equal(destinations.length, 2);
});

test('Strict matches search highlights, adjacent numbers and complete vanity labels', async t => {
  const { page, context, destinations } = await openFixture(t, 'https://www.google.com/search?q=insurance', `
    <style>a { text-decoration: none; color: inherit; }</style>
    <div id="first">Customer Care representatives at 1-<em>800</em>-782-83321-<em>800</em>-782-8332 1-<em>800-STATE-FARM (800</em>-782-8332), call for roadside assistance.</div>
    <div id="second">Call <b>1-800-STATE-FARM</b> (800-782-8332800- ... <a href="/more">Read more</a></div>
    <div id="unrelated">
      <p>650-<em hidden>555</em>-0101</p><p>650-<a href="/other">555</a>-0102</p>
      <div>650-</div><div>555-0103</div><p><b>650</b>5550104</p>
      <code>650-<b>555</b>-0105</code><button>650-<b>555</b>-0106</button>
      <div contenteditable>650-<b>555</b>-0107</div><p>SKU<em>650-555-0108</em>XYZ</p>
      <p>650-<br>555-0109</p><span>650-</span><span style="display:block">555-0111</span>
    </div>
    <div id="late"></div>
    <script>
      window.before = document.body.textContent;
    </script>`, { nanpMode: 'strict' });
  const links = selector => page.locator(selector + ' a[data-tel-linkifier]').evaluateAll(
    list => list.map(a => [a.textContent, a.getAttribute('href')]));
  const expected = [
    ['1-800-782-8332', 'tel:18007828332'], ['1-800-782-8332', 'tel:18007828332'],
    ['1-800-STATE-FARM', 'tel:18007828332'], ['800-782-8332', 'tel:8007828332']
  ];
  await page.waitForSelector('#first a[data-tel-linkifier]');
  assert.deepEqual(await links('#first'), expected);
  assert.equal(await page.locator('#first a').first().evaluate(a => getComputedStyle(a).textDecorationLine), 'underline');
  assert.deepEqual(await links('#second'), expected.slice(2));
  assert.deepEqual(await links('#unrelated'), []);
  assert.equal(await page.locator('#second a[href="/more"]').textContent(), 'Read more');
  assert.equal(await page.locator('a a').count(), 0);
  assert.equal(await page.evaluate(() => window.before === document.body.textContent), true);
  const highlights = await page.locator('#first em').allTextContents();
  assert.equal(highlights.join(''), '800800800-STATE-FARM (800');
  await page.evaluate(() => {
    document.querySelector('#late').innerHTML = 'Call <span>650-</span><strong>555</strong>-0110.';
  });
  await page.waitForSelector('#late a[href="tel:6505550110"]');
  const popup = context.waitForEvent('page');
  await page.locator('#first a').nth(2).click();
  const voice = await popup;
  await voice.waitForLoadState();
  assert.deepEqual(destinations, ['https://voice.google.com/u/0/calls?a=nc,%2B18007828332']);
});

test('right-clicking a nested link label sends the destination to Chrome’s menu', async t => {
  const { worker, page, destinations } = await openFixture(t, 'https://mail.google.com/mail/u/0/', `
    <a href="TEL:%2B18007828332;ext=222"><b>Call</b></a>
    <a href="tel:6505550101"><svg width="32" height="32"><rect width="32" height="32"/></svg></a>`);
  // Chrome has no API to read the native menu. Observe successful updates
  // while still invoking Chrome's real contextMenus.update implementation.
  await worker.evaluate(() => {
    const update = chrome.contextMenus.update.bind(chrome.contextMenus);
    globalThis.titles = [];
    chrome.contextMenus.update = (id, changes, done) => update(id, changes, () => {
      if (!chrome.runtime.lastError && changes.visible) titles.push(changes.title);
      done();
    });
  });
  const waitForTitle = title => worker.evaluate(async expected => {
    for (let i = 0; i < 100; i++) {
      if (titles.at(-1) === expected) return;
      await new Promise(resolve => setTimeout(resolve, 20));
    }
    throw new Error('Expected ' + expected + ', received ' + JSON.stringify(titles));
  }, title);
  await page.locator('b').hover();
  await waitForTitle("Call '(800) 782-8332'");
  await page.locator('b').click({ button: 'right' });
  await page.locator('rect').click({ button: 'right' });
  await waitForTitle("Call '(650) 555-0101'");
  assert.deepEqual(destinations, []);
});

test('right-click opener works with popup blocking on and no activation in the page', async t => {
  const { page, context, worker, destinations } = await openFixture(t,
    'https://mail.google.com/mail/u/0/', '<p>Call 650-555-0111</p>');
  // Playwright's DOM queries synthesize activation. Only inspect via CDP here.
  const client = await context.newCDPSession(page);
  const { result } = await client.send('Runtime.evaluate', {
    expression: 'navigator.userActivation.isActive', userGesture: false
  });
  assert.equal(result.value, false);
  const popup = context.waitForEvent('page');
  await worker.evaluate(async () => {
    const [tab] = await chrome.tabs.query({ active: true, lastFocusedWindow: true });
    const url = PhonePatternSettings.googleVoiceCallUrl({ selectionText: '650-555-0111' });
    await openVoiceCall(url, tab);
  });
  const voice = await popup;
  await voice.waitForLoadState();
  assert.equal(await voice.evaluate(() => window.opener), null);
  assert.deepEqual(destinations, ['https://voice.google.com/u/0/calls?a=nc,%2B16505550111']);
  assert.equal(context.pages().length, 2, 'only one Voice window was opened');
});

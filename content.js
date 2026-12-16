// content.js
// Non-blocking, safer phone-linkifier for Chrome extensions

// Run only in top frame
if (window.top !== window.self) {
  // don't run in iframes
  console.debug('phone-linkifier: running in iframe — skipping');
} else {
  (function () {
    'use strict';

    const phonePatterns = window.PhonePatternSettings;
    const placesPhone = 'a[href="#"][data-local-attribute="d3ph"]';
    const phoneSelector = location.origin === 'https://www.google.com'
      ? `a[href^="tel:" i], ${placesPhone}`
      : 'a[href^="tel:" i]';
    let activePatternSettings = phonePatterns.getDefaultSettings();

    // Tags/containers to ignore
    const SKIP_TAGS = new Set([
      'A', 'SCRIPT', 'STYLE', 'HEAD', 'NOSCRIPT', 'INPUT', 'TEXTAREA', 'SELECT',
      'OPTION', 'BUTTON', 'CANVAS', 'SVG', 'PRE', 'CODE', 'IFRAME', 'OBJECT',
      'TIME', 'DATA', 'METER', 'PROGRESS', 'MATH'
    ]);

    // Apply limits per scan so new messages on long-lived pages still get processed.
    const MAX_TEXT_NODES_TO_PROCESS = 15000;
    const INLINE_TAGS = new Set(['B', 'EM', 'I', 'MARK', 'SMALL', 'SPAN', 'STRONG', 'U']);
    const MAX_INLINE_RUN_TEXT_LENGTH = 512;
    const MAX_INLINE_RUN_TEXT_NODES = 24;
    const INLINE_RUN_ASCEND_LIMIT = 5;
    const MAX_PROMISCUOUS_ANCHORS_TO_PROCESS = 400;

    let visibilityCache = new WeakMap();
    const replacedText = new WeakSet();
    const originalLinks = new WeakMap();
    const createdLinks = new WeakSet();
    let mutationTimer = null;
    const mutationRoots = new Set();

    // Debug flag (set to false for production to remove logs)
    const DEBUG = false;

    const scheduleIdle = (fn) => {
      if (typeof requestIdleCallback === 'function') {
        requestIdleCallback(fn, { timeout: 500 });
      } else {
        setTimeout(fn, 50);
      }
    };

    function isVisibleEnough(el) {
      // Walk up a few ancestors checking things cheaply and caching results
      let depth = 0;
      while (el && el.nodeType === Node.ELEMENT_NODE && depth < 10) {
        if (visibilityCache.has(el)) {
          if (!visibilityCache.get(el)) return false;
        } else {
          // cheap checks first
          if (el.hidden || el.getAttribute && el.getAttribute('aria-hidden') === 'true') {
            visibilityCache.set(el, false);
            return false;
          }
          // Slightly more expensive check
          try {
            const s = getComputedStyle(el);
            if (s.display === 'none' || s.visibility === 'hidden' || parseFloat(s.opacity) === 0) {
              visibilityCache.set(el, false);
              return false;
            }
            visibilityCache.set(el, true);
          } catch (err) {
            // getComputedStyle might throw on some exotic nodes; assume visible
            visibilityCache.set(el, true);
          }
        }
        el = el.parentElement;
        depth++;
      }
      return true;
    }

    function shouldSkipTextNode(textNode) {
      if (!textNode || !textNode.parentNode) return true;
      const parent = textNode.parentNode;
      if (parent.nodeType !== Node.ELEMENT_NODE) return true;

      if (parent.isContentEditable) return true;
      // A search highlight can also be inside a link, button or code sample.
      for (let el = parent; el; el = el.parentElement) {
        if (SKIP_TAGS.has(el.tagName)) return true;
      }
      return false;
    }

    function createPhoneLink(tel) {
      const link = document.createElement('a');
      link.setAttribute('href', `tel:${tel}`);
      // Search snippets often override link colors and remove underlines.
      link.style.textDecorationLine = 'underline';
      link.dataset.telLinkifier = '1';
      createdLinks.add(link);
      return link;
    }

    function linkifyTextNode(textNode) {
      if (textNode.length < 7) return;
      const parent = textNode.parentElement;
      const text = textNode.data;
      const matches = phonePatterns.findPhoneMatches(text, activePatternSettings);
      if (!matches.length || !isVisibleEnough(parent)) return;

      const frag = document.createDocumentFragment();
      let lastIndex = 0;
      for (const match of matches) {
        if (match.start > lastIndex) frag.append(text.slice(lastIndex, match.start));
        const link = createPhoneLink(match.tel);
        link.textContent = match.text;
        frag.appendChild(link);
        lastIndex = match.end;
      }
      if (lastIndex < text.length) frag.append(text.slice(lastIndex));
      parent.replaceChild(frag, textNode);
      replacedText.add(textNode);
    }

    function collectTextNodes(root, nodes) {
      try {
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
        let node;
        while ((node = walker.nextNode())) {
          // Keep short digit fragments for numbers split across inline tags.
          const text = node.data;
          if (!/\d/.test(text)) continue;
          if (text.length < 7 && !node.previousSibling && !node.nextSibling &&
              !INLINE_TAGS.has(node.parentElement?.tagName)) continue;
          if (shouldSkipTextNode(node)) continue;
          nodes.push(node);
          if (nodes.length >= MAX_TEXT_NODES_TO_PROCESS) break;
        }
      } catch (err) {
        // TreeWalker may throw on unusual roots; ignore
        if (DEBUG) console.debug('phone-linkifier: TreeWalker error', err);
      }
    }

    // Walk only through adjacent formatting. Neither links nor block elements
    // can become part of a number, even when their combined text looks valid.
    function adjacentText(node, forward) {
      const sibling = forward ? 'nextSibling' : 'previousSibling';
      const child = forward ? 'firstChild' : 'lastChild';
      let depth = 0;
      while (!node[sibling]) {
        node = node.parentElement;
        if (!node || !INLINE_TAGS.has(node.tagName) || ++depth > INLINE_RUN_ASCEND_LIMIT) return null;
      }
      node = node[sibling];
      while (node && node.nodeType === Node.ELEMENT_NODE && INLINE_TAGS.has(node.tagName)) {
        if (node.isContentEditable || ++depth > INLINE_RUN_ASCEND_LIMIT * 2) return null;
        node = node[child];
      }
      return node?.nodeType === Node.TEXT_NODE ? node : null;
    }

    function inlineRun(seed) {
      const nodes = [seed];
      let length = seed.length;
      for (const forward of [false, true]) {
        let node = seed;
        while ((node = adjacentText(node, forward))) {
          length += node.length;
          if (nodes.length >= MAX_INLINE_RUN_TEXT_NODES || length > MAX_INLINE_RUN_TEXT_LENGTH) break;
          if (forward) nodes.push(node);
          else nodes.unshift(node);
        }
      }
      return nodes;
    }

    function getTextPosition(nodeMap, index, isEnd = false) {
      for (const item of nodeMap) {
        if (index >= item.start && (index < item.end || (isEnd && index === item.end))) {
          return {
            node: item.node,
            offset: Math.min(index - item.start, item.node.data.length)
          };
        }
      }
      return null;
    }

    function linkifyCandidate(seed, seen) {
      if (seen.has(seed) || !seed.isConnected || shouldSkipTextNode(seed)) return;
      if (!seed.previousSibling && !seed.nextSibling && !INLINE_TAGS.has(seed.parentElement.tagName)) {
        linkifyTextNode(seed);
        return;
      }
      const nodes = inlineRun(seed);
      if (nodes.length === 1) {
        linkifyTextNode(seed);
        return;
      }

      // Match the visible label before linking any of its component pieces.
      // A short highlight can contain an area code, or even just one digit.
      let text = '';
      const textNodes = nodes.map(node => {
        seen.add(node);
        const start = text.length;
        text += node.data;
        return { node, start, end: text.length };
      });
      const matches = phonePatterns.findPhoneMatches(text, activePatternSettings);
      // Work backwards so offsets before each replacement remain valid.
      for (let i = matches.length - 1; i >= 0; i--) {
        const match = matches[i];
        const startPosition = getTextPosition(textNodes, match.start);
        const endPosition = getTextPosition(textNodes, match.end, true);

        if (!startPosition || !endPosition) continue;
        if (!startPosition.node.isConnected || !endPosition.node.isConnected) continue;

        try {
          const range = document.createRange();
          range.setStart(startPosition.node, startPosition.offset);
          range.setEnd(endPosition.node, endPosition.offset);
          // Do not wrap a hidden or block-styled span simply because it
          // uses the same tag as an inline highlight.
          const common = range.commonAncestorContainer;
          const crossesBlock = node => {
            if (node === common) return false;
            for (let el = node.parentElement; el && el !== common; el = el.parentElement) {
              const display = getComputedStyle(el).display;
              if (display !== 'inline' && display !== 'contents') return true;
            }
            return false;
          };
          if (range.toString() !== match.text || textNodes.some(item =>
            item.start < match.end && item.end > match.start &&
            (!isVisibleEnough(item.node.parentElement) || crossesBlock(item.node))
          )) continue;

          const a = createPhoneLink(match.tel);
          a.appendChild(range.extractContents());
          range.insertNode(a);
        } catch (err) {
          if (DEBUG) console.debug('phone-linkifier: inline linkify failed', err);
        }
      }
    }

    function canConvertAnchorTextToPhone(text, match) {
      if (!text || text.length > 80 || !match) return false;

      const before = text.slice(0, match.start).trim();
      const after = text.slice(match.end).trim();
      return /^(?:phone|tel|call|fax)?\s*:?\s*$/i.test(before) && !after;
    }

    function processPromiscuousPhoneAnchors(root, budget) {
      if (!budget) return 0;
      const anchors = root.matches('a') ? [root] : root.querySelectorAll('a');
      for (const anchor of anchors) {
        if (!budget) break;
        budget--;
        const href = anchor.getAttribute('href') || '';
        if (href.toLowerCase().startsWith('tel:')) continue;
        // Keep Google's scripted phone controls intact for the event handler.
        if (href === '#' && anchor.matches(placesPhone)) continue;

        const text = (anchor.textContent || '').replace(/\s+/g, ' ').trim();
        if (!/\d/.test(text) || text.length > 80) continue;

        const matches = phonePatterns.findPhoneMatches(text, activePatternSettings);
        if (matches.length !== 1 || !canConvertAnchorTextToPhone(text, matches[0])) continue;

        if (matches[0].patternId !== 'nanp' || !isVisibleEnough(anchor)) continue;
        originalLinks.set(anchor, anchor.getAttribute('href'));
        anchor.setAttribute('href', `tel:${matches[0].tel}`);
        anchor.dataset.telLinkifier = '1';
      }
      return budget;
    }

    function processInBatches(items, batchSize, process) {
      if (!items.length) return;
      const settings = activePatternSettings;
      let index = 0;
      function step(deadline) {
        if (settings !== activePatternSettings) return;
        const start = index;
        const end = Math.min(items.length, start + batchSize);
        while (index < end) {
          // A timed-out idle callback has zero spare time. Still make progress.
          if (deadline && deadline.timeRemaining() < 4 && (!deadline.didTimeout || index > start)) break;
          process(items[index++]);
        }
        if (index < items.length) scheduleIdle(step);
      }
      scheduleIdle(step);
    }

    function processRoots(roots) {
      const { nanp, nanpMode } = activePatternSettings;
      const promiscuous = nanp && nanpMode === 'promiscuous';
      const nodes = [];
      let anchorBudget = MAX_PROMISCUOUS_ANCHORS_TO_PROCESS;
      visibilityCache = new WeakMap();
      for (const root of roots) {
        if (promiscuous) anchorBudget = processPromiscuousPhoneAnchors(root, anchorBudget);
        collectTextNodes(root, nodes);
        if (nodes.length >= MAX_TEXT_NODES_TO_PROCESS) break;
      }
      const seen = new WeakSet();
      processInBatches(nodes, 250, node => linkifyCandidate(node, seen));
    }

    function processDocumentInitial() {
      const settings = activePatternSettings;
      scheduleIdle(() => {
        if (document.body && settings === activePatternSettings) processRoots([document.body]);
      });
    }

    function unlinkGeneratedLinks() {
      const parents = new Set();
      for (const link of document.querySelectorAll('a[data-tel-linkifier="1"]')) {
        if (originalLinks.has(link)) {
          const href = originalLinks.get(link);
          if (href === null) link.removeAttribute('href');
          else link.setAttribute('href', href);
          originalLinks.delete(link);
          delete link.dataset.telLinkifier;
        } else if (createdLinks.has(link)) {
          parents.add(link.parentNode);
          link.replaceWith(...link.childNodes);
        }
      }
      for (const parent of parents) parent.normalize();
    }

    function followVoiceLink(url) {
      // A detached link avoids the site's click handlers. Unlike a popup,
      // normal link navigation also works without transient page activation.
      const link = document.createElement('a');
      link.href = url;
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
      link.click();
    }

    chrome.runtime.onMessage.addListener((message, sender, respond) => {
      if (sender.id !== chrome.runtime.id || message?.type !== 'phoneLinkifierOpenVoice') return;
      if (!message.url?.startsWith('https://voice.google.com/u/0/calls?a=nc,')) {
        respond(false);
        return;
      }
      followVoiceLink(message.url);
      respond(true);
    });

    // Handle both existing tel: anchors (including Gmail's) and our links.
    // Keep the actual href intact for copy, modified clicks and other dialers.
    window.addEventListener('click', (event) => {
      if (!event.isTrusted || event.defaultPrevented || event.button !== 0 ||
          event.altKey || event.ctrlKey || event.metaKey || event.shiftKey) return;
      if (!chrome.runtime?.id || event.target?.isContentEditable) return;
      const linkUrl = getTelLinkUrl(event.target);
      if (!linkUrl) return;
      const voiceUrl = phonePatterns.googleVoiceCallUrl({ linkUrl });
      if (!voiceUrl) return;

      // Cancel synchronously. Only an actual phone click needs a storage read.
      event.preventDefault();
      event.stopPropagation();
      openPhoneLink(linkUrl, voiceUrl);
    }, true);

    async function openPhoneLink(linkUrl, voiceUrl) {
      // A suspended tab can miss changes. Use the saved app for this click,
      // even if the page was opened with a different dialer selected.
      try {
        const { callProvider } = await phonePatterns.loadSettings();
        if (!chrome.runtime?.id) return;
        if (callProvider === 'voice') followVoiceLink(voiceUrl);
        else window.location.assign(linkUrl);
      } catch (err) {
        console.warn('Phone Linkifier could not open the selected dialer:', err);
      }
    }

    function placesTelUrl(link) {
      // Google Search puts the number in the label of a scripted "#" link.
      // Only accept the number when the accessible and displayed values agree.
      if (location.pathname !== '/search' || link.isContentEditable) return '';
      const label = link.querySelector('[aria-label]')?.getAttribute('aria-label');
      const match = /^Call Phone Number\s+(.+)$/i.exec(label || '');
      if (!match) return '';
      const text = link.textContent.replace(/[\u200b\u200e\u200f]/g, '').trim();
      const number = phonePatterns.googleVoiceNumber({ selectionText: text });
      if (!number || number !== phonePatterns.googleVoiceNumber({ selectionText: match[1] })) return '';
      return 'tel:' + number;
    }

    function getTelLinkUrl(eventTarget, forContextMenu = false) {
      const element = eventTarget && eventTarget.nodeType === Node.ELEMENT_NODE
        ? eventTarget
        : eventTarget && eventTarget.parentElement;

      if (!element || typeof element.closest !== 'function') return '';

      const link = element.closest(phoneSelector);
      if (!link) return '';
      if (link.getAttribute('href') !== '#') return link.href;

      const tel = placesTelUrl(link);
      if (tel && forContextMenu) {
        // Chrome snapshots the actual href for contextMenus.onClicked.
        // Restore Google's link as soon as the menu has captured the number.
        link.setAttribute('href', tel);
        setTimeout(() => {
          if (link.getAttribute('href') === tel) link.setAttribute('href', '#');
        }, 0);
      }
      return tel;
    }

    let lastMenuLink = '';
    let lastMenuUpdate = -Infinity;
    let hoverTimer = null;

    function sendMenuContext(linkUrl, selectionText = '') {
      if (!chrome.runtime?.id) return;
      // A single right-click fires multiple events. Recheck the destination,
      // but avoid waking the worker again for the same recent preview.
      const now = performance.now();
      if (linkUrl && linkUrl === lastMenuLink && now - lastMenuUpdate < 250) return;
      lastMenuLink = linkUrl;
      lastMenuUpdate = now;
      chrome.runtime.sendMessage({
        type: 'phoneLinkifierContextMenu',
        selectionText,
        linkUrl
      }, () => {
        // Reading lastError prevents noisy console output if the extension is reloading.
        void chrome.runtime.lastError;
      });
    }

    // Some Chrome builds take a snapshot of the menu on mouse-down. Prepare
    // the title as a phone link gains focus, without sending selected text.
    let hoveredLink = '';
    function prepareLinkMenu(event) {
      if (!event.isTrusted) return;
      const linkUrl = getTelLinkUrl(event.target);
      if (linkUrl === hoveredLink) return;
      hoveredLink = linkUrl;
      clearTimeout(hoverTimer);
      if (!linkUrl) {
        if (lastMenuLink) sendMenuContext('');
        return;
      }
      // Passing over a list of contacts should not message the worker for
      // every row. A right-click bypasses this short delay.
      hoverTimer = setTimeout(() => {
        if (window.getSelection()?.isCollapsed) sendMenuContext(linkUrl);
      }, 35);
    }

    function updateContextMenuForRightClick(event) {
      clearTimeout(hoverTimer);
      const selectionText = String(window.getSelection() || '').trim();
      const linkUrl = selectionText ? '' : getTelLinkUrl(event.target, event.type === 'contextmenu');
      sendMenuContext(linkUrl, selectionText);
    }

    function updateContextMenuBeforeRightClick(event) {
      if (event.button !== 2) return;
      updateContextMenuForRightClick(event);
    }

    document.addEventListener('pointerover', prepareLinkMenu, true);
    document.addEventListener('focusin', prepareLinkMenu, true);
    document.addEventListener('pointerdown', updateContextMenuBeforeRightClick, true);
    document.addEventListener('contextmenu', updateContextMenuForRightClick, true);

    function processMutations() {
      mutationTimer = null;
      const roots = [];
      // Check only ancestors, never every pair of siblings.
      for (const root of mutationRoots) {
        if (!root.isConnected) continue;
        let ancestor = root.parentElement;
        while (ancestor && !mutationRoots.has(ancestor)) ancestor = ancestor.parentElement;
        if (!ancestor) roots.push(root);
      }
      mutationRoots.clear();
      if (roots.length) processRoots(roots);
    }

    const observer = new MutationObserver((mutations) => {
      for (const m of mutations) {
        if (m.type === 'characterData') {
          if (m.target.parentElement) mutationRoots.add(m.target.parentElement);
          continue;
        }
        // One replaceChild record contains our link AND any surrounding text.
        if (m.removedNodes.length === 1 && replacedText.delete(m.removedNodes[0])) continue;
        for (const added of m.addedNodes) {
          if (added.nodeType === Node.TEXT_NODE && added.parentElement) {
            mutationRoots.add(added.parentElement);
          } else if (added.nodeType === Node.ELEMENT_NODE && !added.dataset?.telLinkifier) {
            mutationRoots.add(added);
          }
        }
      }
      // Bound the wait even on pages with a constant stream of changes.
      if (mutationRoots.size && !mutationTimer) mutationTimer = setTimeout(processMutations, 120);
    });

    // Start observing after body exists (or wait for DOMContentLoaded)
    function startObserver() {
      if (!document.body) {
        if (DEBUG) console.debug('phone-linkifier: document.body not available yet, delaying observer start');
        setTimeout(startObserver, 50); // Retry after a short delay
        return;
      }
      try {
        observer.observe(document.body, { childList: true, subtree: true, characterData: true });
      } catch (err) {
        // if something goes wrong, bail silently
        if (DEBUG) console.warn('phone-linkifier: observer failed to start', err);
      }
    }

    async function initialize() {
      activePatternSettings = await phonePatterns.loadSettings();

      if (document.readyState === 'loading') {
        window.addEventListener('DOMContentLoaded', () => {
          processDocumentInitial();
          startObserver();
        }, { once: true });
      } else {
        processDocumentInitial();
        startObserver();
      }
    }

    if (chrome.storage && chrome.storage.onChanged) {
      chrome.storage.onChanged.addListener((changes, areaName) => {
        if (areaName !== 'sync' || !changes[phonePatterns.STORAGE_KEY]) return;

        const next = phonePatterns.mergeSettings(changes[phonePatterns.STORAGE_KEY].newValue);
        // A routing change alone should not tear down and re-create page links.
        if (phonePatterns.PATTERN_DEFINITIONS.every(({ id, modeSetting }) =>
          next[id] === activePatternSettings[id] &&
          (!modeSetting || next[modeSetting] === activePatternSettings[modeSetting])
        )) {
          return;
        }
        activePatternSettings = next;
        clearTimeout(mutationTimer);
        mutationTimer = null;
        mutationRoots.clear();
        unlinkGeneratedLinks();
        observer.takeRecords(); // The fresh full scan includes these changes.
        processDocumentInitial();
      });
    }

    initialize().catch((err) => {
      if (DEBUG) console.warn('phone-linkifier: failed to load settings', err);
      activePatternSettings = phonePatterns.getDefaultSettings();
      processDocumentInitial();
      startObserver();
    });

  })();
}

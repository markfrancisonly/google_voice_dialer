// background.js (Service Worker for Manifest V3)

importScripts('phonePatterns.js');

const MENU_CALL_SELECTION = 'callPhone';
const GENERIC_LINK_TITLE = 'Call link phone number';
let titleTimer = null;

async function openVoiceCall(url, tab) {
  // The top frame can follow a normal link into the installed Voice app.
  // A restricted page or a tab from before installation may have no listener.
  if (typeof tab?.id === 'number') {
    try {
      const handled = await chrome.tabs.sendMessage(tab.id, {
        type: 'phoneLinkifierOpenVoice', url
      }, { frameId: 0 });
      if (handled === true) return;
    } catch {
      // Fall back to a tab when the content script is unavailable.
    }
  }
  await chrome.tabs.create({ url });
}

async function showInvalidPhoneToast(tab, message) {
  if (!tab || typeof tab.id !== 'number') return;

  try {
    await chrome.scripting.executeScript({
      target: { tabId: tab.id },
      func: (toastMessage) => {
        // Remove any existing toasts first (prevent stacking)
        const oldToasts = document.querySelectorAll('.phone-linkifier-toast');
        oldToasts.forEach(t => t.remove());

        // Create new toast
        const toast = document.createElement('div');
        toast.className = 'phone-linkifier-toast';
        toast.textContent = toastMessage;
        toast.style.cssText = `
          position: fixed;
          bottom: 24px;
          right: 24px;
          background-color: rgba(0, 0, 0, 0.88);
          color: white;
          padding: 12px 20px;
          border-radius: 8px;
          font-family: system-ui, -apple-system, sans-serif;
          font-size: 14px;
          z-index: 999999999;
          box-shadow: 0 4px 20px rgba(0,0,0,0.4);
          max-width: 380px;
          line-height: 1.4;
          pointer-events: none;
          transition: opacity 0.4s ease;
        `;
        document.body.appendChild(toast);

        // Fade out and remove after 4 seconds
        setTimeout(() => {
          toast.style.opacity = '0';
          setTimeout(() => toast.remove(), 500);
        }, 4000);
      },
      args: [message]
    });
  } catch (err) {
    console.warn('Could not show invalid phone number toast:', err);
  }
}

function registerContextMenus() {
  chrome.contextMenus.removeAll(() => {
    chrome.contextMenus.create({
      id: MENU_CALL_SELECTION,
      title: "Call '%s'",
      contexts: ["selection", "link"],
      visible: false
    });
  });
}

chrome.runtime.onInstalled.addListener(registerContextMenus);
chrome.runtime.onStartup.addListener(registerContextMenus);

// Chrome shares this menu across tabs. Keep the number only for the current
// right-click and drop it before the worker goes idle.
function cancelTitleReset() {
  if (titleTimer === null) return;
  clearTimeout(titleTimer);
  titleTimer = null;
  chrome.tabs.onActivated.removeListener(resetLinkTitle);
}

function resetLinkTitle() {
  cancelTitleReset();
  chrome.contextMenus.update(MENU_CALL_SELECTION, { title: GENERIC_LINK_TITLE }, () => {
    void chrome.runtime.lastError;
  });
}

function updateContextMenuVisibility(context, shouldRefresh) {
  const hasSelection = Boolean(context.selectionText && context.selectionText.trim());
  const hasTelLink = /^tel:/i.test(context.linkUrl);
  const number = !hasSelection && hasTelLink && PhonePatternSettings.googleVoiceNumber(context);
  let title = hasSelection ? "Call '%s'" : GENERIC_LINK_TITLE;

  cancelTitleReset();
  if (number) {
    const display = number.replace(/^\+1(\d{3})(\d{3})(\d{4})$/, '($1) $2-$3');
    title = `Call '${display}'`;
    titleTimer = setTimeout(resetLinkTitle, 5000);
    chrome.tabs.onActivated.addListener(resetLinkTitle);
  }

  chrome.contextMenus.update(MENU_CALL_SELECTION, {
    title,
    visible: hasSelection || hasTelLink
  }, () => {
    void chrome.runtime.lastError;
    if (shouldRefresh && chrome.contextMenus.refresh) {
      chrome.contextMenus.refresh();
    }
  });
}

if (chrome.contextMenus.onShown) {
  chrome.contextMenus.onShown.addListener((info) => {
    updateContextMenuVisibility(info, true);
  });
}

chrome.runtime.onMessage.addListener((message) => {
  if (!message || message.type !== 'phoneLinkifierContextMenu') return;

  updateContextMenuVisibility(message, false);
});

chrome.contextMenus.onClicked.addListener(async (info, tab) => {
  if (info.menuItemId !== MENU_CALL_SELECTION) return;

  let callProvider;
  try {
    ({ callProvider } = await PhonePatternSettings.loadSettings());
  } catch {
    await showInvalidPhoneToast(tab, 'Could not read the selected dialer. Try again.');
    return;
  }
  const tel = PhonePatternSettings.googleVoiceNumber(info);
  if (!tel) {
    const message = info.selectionText
      ? 'Select one complete phone number to call'
      : 'This tel link is not a valid phone number';
    await showInvalidPhoneToast(tab, message);
    return;
  }

  try {
    if (callProvider === 'voice') {
      await openVoiceCall(PhonePatternSettings.googleVoiceCallUrl(info), tab);
    } else {
      await chrome.scripting.executeScript({
        target: { tabId: tab.id },
        func: (number) => window.location.assign('tel:' + number),
        args: [tel]
      });
    }
  } catch (err) {
    console.error('Error opening phone link:', err);
  }
});

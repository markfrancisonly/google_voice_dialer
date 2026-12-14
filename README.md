# Google Voice Dialer

**Dial phone numbers from any app in Windows using Google Voice phone service.**

Click a `tel:` or `callto:` link and have it open directly in the Google Voice web app (PWA) or Chrome — no copy/paste, no fumbling with your browser.

<img width="1338" height="791" alt="image" src="https://github.com/user-attachments/assets/71faae3b-1ab1-4ca9-8a42-34890e05ab56" />

## Why use it?

- **Seamless calling** – Instantly dial numbers from emails, documents, or CRM tools.
- **Works anywhere** – Any `tel:` or `callto:` link triggers Google Voice.
- **No admin rights required** – Registers as your default TEL handler at the user level.
- **Lightweight & self-contained** – Small executable, no background services.

## What it does

- Registers itself as the default `tel:`/`callto:` handler in Windows.
- Launches the Google Voice PWA via Chrome for quick dialing.
- Automatically detects your installed Chrome/Voice app.
- Supports both portable script use and one-click install to `%APPDATA%`.


## Quick start

```powershell
# Install dependencies (Python 3.11+)
pip install pywin32 pyinstaller pillow pyinstaller_versionfile

# Install as default TEL handler
py google_voice_dialer.py --install

# Remove
py google_voice_dialer.py --uninstall
```

## Phone Number Linkifier for Chrome

Linkifier works on its own. To test a local build, disable any other copy of
Phone Number Linkifier, open `chrome://extensions`, enable Developer mode,
choose **Load unpacked**, and select `Phone Number Linkifier Chrome Extension`
(the folder containing `manifest.json`). Reload existing pages such as Gmail.

**Open phone links in Google Voice** is on by default. A normal click on a
supported `tel:` link opens the [Google Voice call URL](https://support.google.com/voice/answer/3379129?hl=en)
for account `/u/0`. Ten-digit numbers use country code +1. Include the country
code and leading + for international numbers. Voice handles confirmation.
Chrome can open the installed Voice app when it captures links. Otherwise
the URL opens in a browser tab.

Turn the option off to leave clicks to Chrome's current phone handler or the
separate Tel Link Opener extension. The **Call** context menu always opens
Voice for a selected number or phone link. Linkifier leaves Chrome's
protocol settings unchanged.

| US / Canada matching | Examples added at this level |
| --- | --- |
| Strict | `(650) 555-0100`, `650-555-0100`, `650.555.0100` |
| Recommended (default) | `6505550100`, `650 555-0100` |
| Promiscuous | `650 / 555 / 0100`, `650·555·0100`, uneven spacing |

All modes recognize numbers split across bold or highlighted text in search
results. With Vanity enabled, a label such as `1-800-STATE-FARM` stays
intact and dials the first seven letters after the toll-free code.

Promiscuous can also convert existing links labeled with a US or Canadian
number. Switching back restores their original destinations. Matching modes
control detection in page text. Existing phone links still work in all modes.

Run `node --test tests/*.test.cjs` for the matching and call routing tests.
With Playwright and Chromium installed, run `node tests/linkifier.browser.cjs`
to test the unpacked extension in a temporary profile with simulated pages.

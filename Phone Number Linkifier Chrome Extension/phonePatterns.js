// Shared phone-pattern settings and matching helpers for the extension.
(function (global) {
  'use strict';

  const STORAGE_KEY = 'phonePatternSettings';

  const PATTERN_DEFINITIONS = [
    {
      id: 'nanp',
      label: 'US / Canada',
      example: '(650) 618-1499',
      description: 'North American numbers with spaces, dots, dashes, parentheses, or digits only.',
      modeSetting: 'nanpMode',
      modes: [
        {
          value: 'strict',
          label: 'Strict'
        },
        {
          value: 'recommended',
          label: 'Recommended'
        },
        {
          value: 'promiscuous',
          label: 'Promiscuous'
        }
      ],
      defaultEnabled: true
    },
    {
      id: 'international',
      label: 'International',
      example: '+44 20 7008 3100',
      description: 'Numbers outside US and Canada that start with a plus sign.',
      defaultEnabled: true
    },
    {
      id: 'local',
      label: 'Local',
      example: '555-1212',
      description: 'Seven-digit local numbers.',
      defaultEnabled: false
    },
    {
      id: 'vanity',
      label: 'Vanity',
      example: '1-800-FLOWERS',
      description: 'Toll-free numbers containing letters.',
      defaultEnabled: true
    }
  ];

  const CALL_PROVIDERS = Object.freeze({
    default: 'Default dialer',
    voice: 'Google Voice'
  });

  const DEFAULT_SETTINGS = PATTERN_DEFINITIONS.reduce((settings, pattern) => {
    settings[pattern.id] = pattern.defaultEnabled !== false;
    if (pattern.modeSetting) {
      settings[pattern.modeSetting] = 'recommended';
    }
    return settings;
  }, { callProvider: 'default' });

  const MAX_GOOGLE_VOICE_INPUT_LENGTH = 120;
  const PHONE_SEPARATOR_CHARS = '\\s.\\-\\u2010\\u2011\\u2012\\u2013\\u2014\\u2212';
  const PHONE_SEPARATOR = `[${PHONE_SEPARATOR_CHARS}]`;
  const PHONE_DASH = '[\\-\\u2010\\u2011\\u2012\\u2013\\u2014\\u2212]';
  const NANP_SEPARATOR = `(?:${PHONE_DASH}|\\.|\\s+)`;
  const NANP_PAREN_AREA = '\\(\\s*\\d{3}\\s*\\)';
  const NANP_STRICT_PREFIX = `(?:\\+?1${NANP_SEPARATOR})?`;
  const NANP_STRICT_PAREN = `${NANP_PAREN_AREA}\\s+\\d{3}${NANP_SEPARATOR}\\d{4}`;
  const NANP_STRICT_DASHES = `\\d{3}${PHONE_DASH}\\d{3}${PHONE_DASH}\\d{4}`;
  const NANP_STRICT_DOTS = '\\d{3}\\.\\d{3}\\.\\d{4}';
  const NANP_STRICT_SPACES = '\\d{3}\\s+\\d{3}\\s+\\d{4}';
  const NANP_FORMATTED = `${NANP_STRICT_PREFIX}(?:${NANP_STRICT_PAREN}|${NANP_STRICT_DASHES}|${NANP_STRICT_DOTS}|${NANP_STRICT_SPACES})`;
  const JOINED_NANP = `(${NANP_FORMATTED})(?:(${NANP_FORMATTED})|(\\d{3}))`;
  const JOINED_INPUT = new RegExp(`^${JOINED_NANP}`);
  const TRUNCATED_TAIL = new RegExp(`^${PHONE_DASH}\\s*(?:(?:\\.{3}|…)\\s*)?$`);
  const TOLL_FREE = `(?:\\+?1${PHONE_SEPARATOR}?)?(?:800|888|877|866|855|844|833|822)`;
  const VANITY_STANDARD = `${PHONE_SEPARATOR}?[A-Za-z0-9]{3}${PHONE_SEPARATOR}?[A-Za-z0-9]{4}`;
  const VANITY_WORDS = `${PHONE_DASH}[A-Za-z]{2,6}${PHONE_DASH}[A-Za-z]{2,6}`;
  const VANITY_PATTERN = `${TOLL_FREE}(?:${VANITY_WORDS}|${VANITY_STANDARD})`;
  const VANITY_INPUT = new RegExp(`^${VANITY_PATTERN}$`);

  const LETTER_MAP = {
    A: '2', B: '2', C: '2',
    D: '3', E: '3', F: '3',
    G: '4', H: '4', I: '4',
    J: '5', K: '5', L: '5',
    M: '6', N: '6', O: '6',
    P: '7', Q: '7', R: '7', S: '7',
    T: '8', U: '8', V: '8',
    W: '9', X: '9', Y: '9', Z: '9'
  };

  function wholeNumber(pattern) {
    // Don't turn part of a product ID or a longer digit string into a link.
    return new RegExp(`(?<![\\w+])${pattern}(?!\\w)`, 'g');
  }

  function nanpMatcher(pattern) {
    // Consume joined displays before a looser mode can link across the join.
    // They need at least a formatted number (12 chars) and three more digits.
    const single = wholeNumber(pattern);
    const joined = new RegExp(`${JOINED_NANP}|${single.source}`, 'g');
    return text => text.length >= 15 && /\d{4}[\d(+]/.test(text) ? joined : single;
  }

  function flexibleNanp(plus, gap) {
    const prefix = `(?:${plus}1${gap})?`;
    return nanpMatcher(`${prefix}(?:${NANP_PAREN_AREA}|\\d{3})${gap}\\d{3}${gap}\\d{4}`);
  }

  const NANP_MATCHERS = {
    strict: nanpMatcher(NANP_FORMATTED),
    recommended: flexibleNanp('\\+?', `${NANP_SEPARATOR}?`),
    // Require a literal plus before allowing spaces ahead of 1. Starting
    // at arbitrary whitespace would rescan long separator runs repeatedly.
    promiscuous: flexibleNanp('(?:\\+\\s*)?', `[${PHONE_SEPARATOR_CHARS}/\\u00b7]*`)
  };
  const NANP_MODE_VALUES = new Set(Object.keys(NANP_MATCHERS));
  const VANITY_MATCHER = wholeNumber(`(?<!\\w${PHONE_DASH})${VANITY_PATTERN}(?!${PHONE_DASH}\\w)`);

  const MATCHERS = [
    { id: 'nanp', modes: NANP_MATCHERS },
    {
      id: 'international',
      regex: new RegExp(`\\+(?!1(?:\\D|$))\\d{1,3}${PHONE_SEPARATOR}(?:\\d{1,4}${PHONE_SEPARATOR}){1,4}\\d{2,4}`, 'g')
    },
    {
      id: 'local',
      regex: new RegExp(`(?:^|[^\\d${PHONE_SEPARATOR_CHARS}])(\\d{3}${PHONE_SEPARATOR}\\d{4})(?![\\d${PHONE_SEPARATOR_CHARS}])`, 'g'),
      captureGroup: 1
    },
    { id: 'vanity', regex: VANITY_MATCHER }
  ];

  function mergeSettings(settings) {
    const source = settings || {};
    const merged = Object.assign({}, DEFAULT_SETTINGS, source);

    if (typeof source.nanp !== 'boolean') {
      const legacyNanpKeys = [
        'nanpParentheses',
        'nanpDashes',
        'nanpDots',
        'nanpSpaces',
        'digitOnly'
      ];
      const legacyNanpValues = legacyNanpKeys
        .filter((key) => typeof source[key] === 'boolean')
        .map((key) => source[key]);

      if (legacyNanpValues.length > 0) {
        merged.nanp = legacyNanpValues.some(Boolean);
      }
    }

    if (typeof source.local !== 'boolean' && typeof source.localSevenDigit === 'boolean') {
      merged.local = source.localSevenDigit;
    }

    if (merged.nanpMode === 'minimal') {
      merged.nanpMode = 'strict';
    } else if (
      merged.nanpMode === 'standard' ||
      merged.nanpMode === 'balanced' ||
      merged.nanpMode === 'flexible'
    ) {
      merged.nanpMode = 'recommended';
    }

    if (!NANP_MODE_VALUES.has(merged.nanpMode)) {
      merged.nanpMode = DEFAULT_SETTINGS.nanpMode;
    }

    // Preserve 1.3.0's explicitly saved opt-in. New profiles use the system dialer.
    if (!Object.hasOwn(source, 'callProvider') && source.openInVoice === true) {
      merged.callProvider = 'voice';
    }
    delete merged.openInVoice;
    if (typeof merged.callProvider !== 'string' || !Object.hasOwn(CALL_PROVIDERS, merged.callProvider)) {
      merged.callProvider = DEFAULT_SETTINGS.callProvider;
    }
    return merged;
  }

  function vanityDigits(phone) {
    if (!/[A-Za-z]/.test(phone) || !VANITY_INPUT.test(phone)) return null;
    // Keep the full label, but dial only seven subscriber digits. Only the
    // two-word mnemonic form can exceed seven, never a numeric identifier.
    let digits = '';
    for (const char of phone.toUpperCase()) {
      digits += char >= '0' && char <= '9' ? char : LETTER_MAP[char] || '';
    }
    const length = digits.startsWith('1') ? 11 : 10;
    return digits.length >= length ? digits.slice(0, length) : null;
  }

  function joinedNumbers(match) {
    const [whole, first, second, area] = match;
    const end = match.index + whole.length;
    if (/[\w+]/.test(match.input.charAt(match.index - 1)) || /\w/.test(match.input.charAt(end))) return [];
    if (second) return [first, second];

    // A clipped duplicate must repeat this exact area code and end in a
    // dangling dash, optionally followed by the snippet's ellipsis.
    const firstArea = first.replace(/\D/g, '').slice(-10, -7);
    if (area !== firstArea || !TRUNCATED_TAIL.test(match.input.slice(end))) return [];
    return [first];
  }

  function luhnCheck(digits) {
    let sum = 0;
    let shouldDouble = false;
    for (let i = digits.length - 1; i >= 0; i--) {
      let digit = Number(digits[i]);
      if (shouldDouble) {
        digit *= 2;
        if (digit > 9) digit -= 9;
      }
      sum += digit;
      shouldDouble = !shouldDouble;
    }
    return sum % 10 === 0;
  }

  function isProbablyCreditCard(digits) {
    if (digits.length < 13 || digits.length > 19) return false;
    return luhnCheck(digits);
  }

  function normalizeMatch(phone, patternId) {
    if (phone.length > 80) return null;
    const trimmed = phone.trim();
    const hadPlus = trimmed.startsWith('+');
    if (patternId === 'vanity') {
      const digits = vanityDigits(trimmed);
      return digits ? (hadPlus ? '+' : '') + digits : null;
    }
    const digits = trimmed.replace(/\D/g, '');

    if (digits.length < 7 || digits.length > 15) return null;
    if (isProbablyCreditCard(digits)) return null;

    if (patternId === 'nanp') {
      if (!hasBalancedParentheses(trimmed)) return null;
      if (digits.length === 11 && digits.startsWith('1')) {
        return (hadPlus ? '+' : '') + digits;
      }
      if (digits.length === 10 && !hadPlus) {
        return digits;
      }
      return null;
    }

    if (patternId === 'international') {
      if (!hadPlus || digits.startsWith('1')) return null;
      return '+' + digits;
    }

    if (patternId === 'local') {
      return digits.length === 7 ? digits : null;
    }

    return null;
  }

  function collectMatches(text, settings) {
    const enabled = mergeSettings(settings);
    const matches = [];

    function addMatch(patternId, text, start) {
      const tel = normalizeMatch(text, patternId);
      if (tel) matches.push({ patternId, text, tel, start, end: start + text.length });
    }

    for (const matcher of MATCHERS) {
      if (!enabled[matcher.id]) continue;
      if (matcher.id === 'international' && !text.includes('+')) continue;
      if (matcher.id === 'vanity' && !text.includes('8')) continue;

      const regex = matcher.modes ? matcher.modes[enabled.nanpMode](text) : matcher.regex;
      regex.lastIndex = 0;
      let match;
      while ((match = regex.exec(text)) !== null) {
        const phoneText = matcher.captureGroup ? match[matcher.captureGroup] : match[0];
        const relativeIndex = matcher.captureGroup ? match[0].indexOf(phoneText) : 0;
        const start = match.index + relativeIndex;
        if (matcher.id === 'nanp' && start > 0 && /\+\s*$/.test(text.slice(Math.max(0, start - 4), start))) {
          continue;
        }
        if (matcher.id === 'nanp' && match[1]) {
          let offset = start;
          for (const part of joinedNumbers(match)) {
            addMatch('nanp', part, offset);
            offset += part.length;
          }
        } else {
          addMatch(matcher.id, phoneText, start);
        }
      }
    }

    if (matches.length < 2) return matches;
    // After sorting, only the furthest end of earlier candidates matters.
    let coveredEnd = 0;
    return matches
      .sort((a, b) => a.start - b.start || b.end - a.end)
      .filter((match) => {
        const keep = match.start >= coveredEnd;
        coveredEnd = Math.max(coveredEnd, match.end);
        return keep;
      });
  }

  function normalizePhoneForTel(phone, settings, options) {
    const trimmed = phone.trim();
    const matches = collectMatches(trimmed, settings);
    if (matches.length === 0) return null;

    if (options && options.requireFullMatch) {
      const fullMatch = matches.find((match) => match.start === 0 && match.end === trimmed.length);
      return fullMatch ? fullMatch.tel : null;
    }

    return matches[0].tel;
  }

  function hasBalancedParentheses(text) {
    let depth = 0;
    for (const char of text) {
      if (char === '(') depth++;
      if (char === ')') depth--;
      if (depth < 0) return false;
    }
    return depth === 0;
  }

  function passesGoogleVoiceInputPrecheck(phone) {
    if (typeof phone !== 'string') return false;
    const trimmed = phone.trim();
    return Boolean(trimmed) && trimmed.length <= MAX_GOOGLE_VOICE_INPUT_LENGTH;
  }

  function passesGoogleVoiceSanitizedPostcheck(tel) {
    if (typeof tel !== 'string') return false;
    if (!/^\+?\d+$/.test(tel)) return false;
    if (tel.indexOf('+') > 0) return false;

    const digits = tel.replace(/\D/g, '');
    return digits.length >= 7 && digits.length <= 15;
  }

  function sanitizeGoogleVoiceCandidate(phone) {
    let trimmed = phone.trim();
    if (!passesGoogleVoiceInputPrecheck(trimmed)) return null;
    if (!/^(?:\+?\d|\+?\s*\(\s*\d|\(\s*\d)/.test(trimmed)) return null;
    if (!hasBalancedParentheses(trimmed)) return null;

    const display = trimmed.startsWith('(') && trimmed.endsWith(')') ? trimmed.slice(1, -1).trim() : trimmed;
    const joined = JOINED_INPUT.exec(display);
    if (joined) {
      // A selection or existing tel: URI must identify exactly one target.
      const [first, second] = joinedNumbers(joined);
      if (!first) return null;
      if (second && (joined[0].length !== display.length ||
          first.replace(/\D/g, '').slice(-10) !== second.replace(/\D/g, '').slice(-10))) return null;
      trimmed = first;
    }

    const plusCount = (trimmed.match(/\+/g) || []).length;
    if (plusCount > 1 || (plusCount === 1 && !trimmed.startsWith('+'))) return null;

    const digits = /[^+\d\s().-]/.test(trimmed) ? vanityDigits(trimmed) : trimmed.replace(/\D/g, '');
    if (!digits) return null;
    const hadPlus = /^\+/.test(trimmed);
    const shouldUseInternationalPrefix = hadPlus || digits.length > 10;
    const sanitized = (shouldUseInternationalPrefix ? '+' : '') + digits;
    return passesGoogleVoiceSanitizedPostcheck(sanitized) ? sanitized : null;
  }

  function collectGoogleVoiceInputCandidates(text) {
    const candidates = [];
    const numericCandidateRegex = /(?:\+?\d|\+?\s*\(\s*\d|\(\s*\d)[\d\s().-]{5,}\d/g;

    for (const regex of [numericCandidateRegex, VANITY_MATCHER]) {
      regex.lastIndex = 0;
      let match;
      while ((match = regex.exec(text)) !== null) {
        candidates.push({
          text: match[0],
          start: match.index
        });
      }
    }

    return candidates
      .sort((a, b) => a.start - b.start || b.text.length - a.text.length)
      .map((candidate) => candidate.text);
  }

  function sanitizeGoogleVoicePhoneInput(phone, options) {
    if (!passesGoogleVoiceInputPrecheck(phone)) return null;
    const trimmed = phone.trim();

    if (options && options.requireFullMatch) {
      return sanitizeGoogleVoiceCandidate(trimmed);
    }

    for (const candidate of collectGoogleVoiceInputCandidates(trimmed)) {
      const tel = sanitizeGoogleVoiceCandidate(candidate);
      if (tel) return tel;
    }

    return sanitizeGoogleVoiceCandidate(trimmed);
  }

  function isValidGoogleVoicePhoneInput(phone, options) {
    return Boolean(sanitizeGoogleVoicePhoneInput(phone, options));
  }

  function normalizePermissivePhoneForTel(phone, options) {
    return sanitizeGoogleVoicePhoneInput(phone, options);
  }

  // Voice expects a number, not the escaped "tel:..." URI Chrome passes
  // to a registered protocol handler. Never append extension or query digits.
  function googleVoiceNumber({ selectionText, linkUrl }) {
    let number = selectionText?.trim();
    if (!number) {
      if (!/^tel:/i.test(linkUrl)) return null;
      try {
        number = decodeURIComponent(linkUrl.slice(4)).split(/[;?,#]/, 1)[0];
      } catch {
        return null;
      }
    }

    number = number.replace(/^(?:phone|tel|call|fax)\s*:?\s*/i, '')
      .replace(/[\u2010-\u2014\u2212\u00b7/]/g, '-').trim();
    const tel = sanitizeGoogleVoicePhoneInput(number, { requireFullMatch: true });
    if (!tel) return null;
    return /^\d{10}$/.test(tel) ? '+1' + tel : tel;
  }

  function googleVoiceCallUrl(info) {
    const tel = googleVoiceNumber(info);
    return tel ? 'https://voice.google.com/u/0/calls?a=nc,' + encodeURIComponent(tel) : null;
  }

  function loadSettings() {
    return new Promise((resolve, reject) => {
      if (!global.chrome || !chrome.storage || !chrome.storage.sync) {
        resolve(mergeSettings());
        return;
      }

      chrome.storage.sync.get(STORAGE_KEY, (result) => {
        if (chrome.runtime && chrome.runtime.lastError) {
          reject(new Error(chrome.runtime.lastError.message));
          return;
        }

        resolve(mergeSettings(result[STORAGE_KEY]));
      });
    });
  }

  function saveSettings(settings) {
    return new Promise((resolve, reject) => {
      if (!global.chrome || !chrome.storage || !chrome.storage.sync) {
        resolve();
        return;
      }

      chrome.storage.sync.set({ [STORAGE_KEY]: mergeSettings(settings) }, () => {
        if (chrome.runtime && chrome.runtime.lastError) {
          reject(new Error(chrome.runtime.lastError.message));
          return;
        }

        resolve();
      });
    });
  }

  global.PhonePatternSettings = {
    STORAGE_KEY,
    PATTERN_DEFINITIONS,
    CALL_PROVIDERS,
    getDefaultSettings: () => mergeSettings(),
    mergeSettings,
    findPhoneMatches: collectMatches,
    normalizePhoneForTel,
    passesGoogleVoiceInputPrecheck,
    sanitizeGoogleVoicePhoneInput,
    passesGoogleVoiceSanitizedPostcheck,
    isValidGoogleVoicePhoneInput,
    normalizePermissivePhoneForTel,
    googleVoiceNumber,
    googleVoiceCallUrl,
    loadSettings,
    saveSettings
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);

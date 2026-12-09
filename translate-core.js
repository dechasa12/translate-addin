/*
 * One-Click Translate: the parts that talk to the translation service.
 * No Office code here, so it can be tested on its own.
 */
(function (root) {
  "use strict";

  var PROVIDERS = {
    microsoft: {
      name: "Microsoft Translator",
      // Microsoft accepts up to 1,000 pieces and 50,000 characters per request.
      maxItems: 900,
      maxChars: 40000,
    },
    google: {
      name: "Google Cloud Translation",
      // Google accepts up to 128 pieces and about 30,000 characters per request.
      maxItems: 100,
      maxChars: 25000,
    },
  };

  // Used when the language list cannot be downloaded.
  var FALLBACK_LANGUAGES = [
    ["af", "Afrikaans"], ["am", "Amharic"], ["ar", "Arabic"], ["bn", "Bangla"],
    ["zh-Hans", "Chinese (Simplified)"], ["zh-Hant", "Chinese (Traditional)"],
    ["cs", "Czech"], ["da", "Danish"], ["nl", "Dutch"], ["en", "English"],
    ["fi", "Finnish"], ["fr", "French"], ["de", "German"], ["el", "Greek"],
    ["ha", "Hausa"], ["he", "Hebrew"], ["hi", "Hindi"], ["hu", "Hungarian"],
    ["id", "Indonesian"], ["it", "Italian"], ["ja", "Japanese"], ["ko", "Korean"],
    ["ms", "Malay"], ["no", "Norwegian"], ["om", "Oromo"], ["fa", "Persian"],
    ["pl", "Polish"], ["pt", "Portuguese"], ["ro", "Romanian"], ["ru", "Russian"],
    ["so", "Somali"], ["es", "Spanish"], ["sw", "Swahili"], ["sv", "Swedish"],
    ["ti", "Tigrinya"], ["th", "Thai"], ["tr", "Turkish"], ["uk", "Ukrainian"],
    ["ur", "Urdu"], ["vi", "Vietnamese"], ["yo", "Yoruba"], ["zu", "Zulu"],
  ];

  // Google uses slightly different codes for a few languages.
  var GOOGLE_CODE = { "zh-Hans": "zh-CN", "zh-Hant": "zh-TW", "no": "no", "nb": "no" };
  function toGoogleCode(code) { return GOOGLE_CODE[code] || code; }

  /**
   * Split text into pieces at line and paragraph breaks, keeping the breaks,
   * so a translation never moves or loses a line break.
   * Returns [{text, translate}] where translate=false for breaks/blank parts.
   */
  function splitKeepingBreaks(text) {
    var parts = String(text).split(/(\r\n|\r|\n|\u000b|\u2028|\u2029|\t)/);
    return parts.filter(function (p) { return p !== ""; }).map(function (p) {
      return { text: p, translate: isTranslatable(p) };
    });
  }

  // Only send text that contains at least one letter.
  function isTranslatable(s) {
    if (!s || !s.trim()) return false;
    return /\p{L}/u.test(s);
  }

  /** Keep leading/trailing spaces exactly as they were in the original. */
  function keepOuterSpaces(original, translated) {
    var lead = original.match(/^\s*/)[0];
    var trail = original.match(/\s*$/)[0];
    return lead + String(translated).trim() + trail;
  }

  /** Group strings into batches that respect a service's size limits. */
  function makeBatches(strings, maxItems, maxChars) {
    var batches = [];
    var current = [];
    var chars = 0;
    strings.forEach(function (s) {
      if (current.length && (current.length >= maxItems || chars + s.length > maxChars)) {
        batches.push(current);
        current = [];
        chars = 0;
      }
      current.push(s);
      chars += s.length;
    });
    if (current.length) batches.push(current);
    return batches;
  }

  function decodeHtmlEntities(s) {
    return String(s)
      .replace(/&#(\d+);/g, function (_, n) { return String.fromCharCode(Number(n)); })
      .replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&apos;/g, "'")
      .replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&");
  }

  async function readError(res) {
    var body = "";
    try { body = await res.text(); } catch (e) { /* ignore */ }
    var msg = body;
    try {
      var j = JSON.parse(body);
      msg = (j.error && (j.error.message || j.error)) || body;
    } catch (e) { /* not JSON */ }
    if (res.status === 401 || res.status === 403) {
      return "The service rejected your key (" + res.status + "). Check the key" +
        " and, for Microsoft, the region. Details: " + msg;
    }
    if (res.status === 429) {
      return "The service says you've hit your limit (free monthly amount or too many requests at once). Wait a minute and try again. Details: " + msg;
    }
    return "Translation failed (" + res.status + "): " + msg;
  }

  async function translateBatchMicrosoft(texts, settings, from, to, fetchFn) {
    var url = "https://api.cognitive.microsofttranslator.com/translate?api-version=3.0&to=" +
      encodeURIComponent(to) + (from ? "&from=" + encodeURIComponent(from) : "");
    var headers = {
      "Content-Type": "application/json",
      "Ocp-Apim-Subscription-Key": settings.apiKey,
    };
    if (settings.region && settings.region.trim()) {
      headers["Ocp-Apim-Subscription-Region"] = settings.region.trim();
    }
    var res = await fetchFn(url, {
      method: "POST",
      headers: headers,
      body: JSON.stringify(texts.map(function (t) { return { Text: t }; })),
    });
    if (!res.ok) throw new Error(await readError(res));
    var data = await res.json();
    return data.map(function (item) { return item.translations[0].text; });
  }

  async function translateBatchGoogle(texts, settings, from, to, fetchFn) {
    var url = "https://translation.googleapis.com/language/translate/v2?key=" +
      encodeURIComponent(settings.apiKey);
    var body = { q: texts, target: toGoogleCode(to), format: "text" };
    if (from) body.source = toGoogleCode(from);
    var res = await fetchFn(url, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(body),
    });
    if (!res.ok) throw new Error(await readError(res));
    var data = await res.json();
    return data.data.translations.map(function (t) { return decodeHtmlEntities(t.translatedText); });
  }

  /**
   * Translate a list of strings. Repeated strings are sent only once.
   * onProgress(doneCount, totalCount) is called after each batch.
   * Returns a Map original -> translated.
   */
  async function translateAll(strings, settings, from, to, onProgress, fetchFn) {
    fetchFn = fetchFn || root.fetch.bind(root);
    var provider = PROVIDERS[settings.provider];
    if (!provider) throw new Error("Unknown translation service: " + settings.provider);
    if (!settings.apiKey) throw new Error("Add your translation key in Settings first.");

    var unique = Array.from(new Set(strings.map(function (s) { return s.trim(); }).filter(Boolean)));
    var batches = makeBatches(unique, provider.maxItems, provider.maxChars);
    var map = new Map();
    var done = 0;
    var call = settings.provider === "google" ? translateBatchGoogle : translateBatchMicrosoft;

    for (var i = 0; i < batches.length; i++) {
      var batch = batches[i];
      var out = await withRetry(function () { return call(batch, settings, from, to, fetchFn); });
      batch.forEach(function (s, k) { map.set(s, out[k]); });
      done += batch.length;
      if (onProgress) onProgress(done, unique.length);
    }

    // Map every original (with its own spacing) to its translation.
    var result = new Map();
    strings.forEach(function (s) {
      var t = map.get(s.trim());
      result.set(s, t === undefined ? s : keepOuterSpaces(s, t));
    });
    return result;
  }

  async function withRetry(fn) {
    var wait = 1500;
    for (var attempt = 0; ; attempt++) {
      try {
        return await fn();
      } catch (e) {
        var tooMany = /\(429\)|limit/i.test(e.message);
        if (!tooMany || attempt >= 3) throw e;
        await new Promise(function (r) { setTimeout(r, wait); });
        wait *= 2;
      }
    }
  }

  /** Download the list of languages the chosen service supports. */
  async function fetchLanguages(settings, fetchFn) {
    fetchFn = fetchFn || root.fetch.bind(root);
    try {
      if (settings.provider === "google") {
        if (!settings.apiKey) return FALLBACK_LANGUAGES;
        var r = await fetchFn("https://translation.googleapis.com/language/translate/v2/languages?target=en&key=" +
          encodeURIComponent(settings.apiKey));
        if (!r.ok) return FALLBACK_LANGUAGES;
        var d = await r.json();
        return d.data.languages.map(function (l) { return [l.language, l.name]; })
          .sort(function (a, b) { return a[1].localeCompare(b[1]); });
      }
      var res = await fetchFn("https://api.cognitive.microsofttranslator.com/languages?api-version=3.0&scope=translation");
      if (!res.ok) return FALLBACK_LANGUAGES;
      var data = await res.json();
      return Object.keys(data.translation).map(function (code) {
        return [code, data.translation[code].name];
      }).sort(function (a, b) { return a[1].localeCompare(b[1]); });
    } catch (e) {
      return FALLBACK_LANGUAGES;
    }
  }

  var api = {
    PROVIDERS: PROVIDERS,
    FALLBACK_LANGUAGES: FALLBACK_LANGUAGES,
    splitKeepingBreaks: splitKeepingBreaks,
    isTranslatable: isTranslatable,
    keepOuterSpaces: keepOuterSpaces,
    makeBatches: makeBatches,
    translateAll: translateAll,
    fetchLanguages: fetchLanguages,
    decodeHtmlEntities: decodeHtmlEntities,
  };

  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.TranslateCore = api;
})(typeof window !== "undefined" ? window : globalThis);

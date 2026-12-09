/*
 * One-Click Translate: task pane logic for Word and PowerPoint.
 *
 * How it works:
 *  1. Read every piece of text in the selection (or the whole file).
 *  2. Send the text to the translation service in a few large batches.
 *  3. Put each translation back into the same paragraph / text box, so the
 *     paragraph style, font, size, colour, bullets and layout stay as they were.
 */
(function (root) {
  "use strict";

  var Core = root.TranslateCore || (typeof require !== "undefined" ? require("./translate-core.js") : null);
  var SETTINGS_KEY = "oneClickTranslate.settings";
  var WRITE_CHUNK = 200; // how many changes to send to Office at once

  // ---------- Shared helpers ----------

  /** Every "target" is {text, set(newText)}. Collect the strings to translate. */
  function stringsToTranslate(targets) {
    var out = [];
    targets.forEach(function (t) {
      Core.splitKeepingBreaks(t.text).forEach(function (p) { if (p.translate) out.push(p.text); });
    });
    return out;
  }

  /** Rebuild a target's text from its translated pieces. */
  function rebuild(text, map) {
    return Core.splitKeepingBreaks(text).map(function (p) {
      return p.translate && map.has(p.text) ? map.get(p.text) : p.text;
    }).join("");
  }

  async function translateTargets(targets, settings, from, to, onProgress, sync) {
    var strings = stringsToTranslate(targets);
    if (!strings.length) return 0;
    var map = await Core.translateAll(strings, settings, from, to, onProgress);
    var changed = 0;
    for (var i = 0; i < targets.length; i++) {
      var newText = rebuild(targets[i].text, map);
      if (newText !== targets[i].text) {
        targets[i].set(newText);
        changed++;
        if (changed % WRITE_CHUNK === 0) await sync();
      }
    }
    await sync();
    return changed;
  }

  // ---------- Word ----------

  async function collectWordTargets(context, scope) {
    var note = "";
    var range;
    if (scope === "selection") {
      range = context.document.getSelection();
      range.load("text");
      await context.sync();
      if (!range.text || !range.text.trim()) {
        range = context.document.body;
        note = "Nothing was selected, so the whole document was translated.";
      }
    } else {
      range = context.document.body;
    }

    var paragraphs = range.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

    var pictures = paragraphs.items.map(function (p) {
      var pics = p.inlinePictures;
      pics.load("items");
      return pics;
    });
    await context.sync();

    var targets = [];
    var skipped = 0;
    paragraphs.items.forEach(function (p, i) {
      if (!Core.isTranslatable(p.text)) return;
      if (pictures[i].items.length > 0) { skipped++; return; } // replacing would delete the picture
      targets.push({
        text: p.text,
        set: function (newText) { p.insertText(newText, "Replace"); },
      });
    });
    if (skipped) {
      note += (note ? "\n" : "") + skipped + " paragraph(s) that also contain a picture were left as they are, so the picture is not lost.";
    }
    return { targets: targets, note: note };
  }

  async function runWord(scope, settings, from, to, onProgress) {
    return Word.run(async function (context) {
      var c = await collectWordTargets(context, scope);
      var changed = await translateTargets(c.targets, settings, from, to, onProgress, function () { return context.sync(); });
      return { changed: changed, note: c.note, unit: "paragraph" };
    });
  }

  // ---------- PowerPoint ----------

  var TEXT_SHAPE_TYPES = ["GeometricShape", "TextBox", "Placeholder", "Unsupported"];

  function pptSupports(version) {
    return Office.context.requirements.isSetSupported("PowerPointApi", version);
  }

  /** Turn a list of PowerPoint shapes into text targets (handles groups and tables when supported). */
  async function collectFromShapes(context, shapes, targets) {
    var textShapes = shapes.filter(function (s) { return TEXT_SHAPE_TYPES.indexOf(s.type) !== -1; });
    var groups = shapes.filter(function (s) { return s.type === "Group"; });
    var tables = shapes.filter(function (s) { return s.type === "Table"; });

    // Text boxes, titles, placeholders, shapes with text.
    var ranges = textShapes.map(function (s) {
      var r = s.textFrame.textRange;
      r.load("text");
      return r;
    });
    try {
      await context.sync();
      ranges.forEach(addRange);
    } catch (e) {
      // One shape could not be read (for example a picture placeholder). Read them one by one instead.
      for (var i = 0; i < textShapes.length; i++) {
        try {
          var r = textShapes[i].textFrame.textRange;
          r.load("text");
          await context.sync();
          addRange(r);
        } catch (ignored) { /* shape has no text */ }
      }
    }

    function addRange(r) {
      if (Core.isTranslatable(r.text)) {
        targets.push({ text: r.text, set: function (t) { r.text = t; } });
      }
    }

    // Grouped shapes (PowerPoint API 1.8+).
    if (groups.length && pptSupports("1.8")) {
      for (var g = 0; g < groups.length; g++) {
        try {
          var inner = groups[g].group.shapes;
          inner.load("items/type");
          await context.sync();
          await collectFromShapes(context, inner.items, targets);
        } catch (ignored) { /* skip this group */ }
      }
    }

    // Tables (PowerPoint API 1.8+).
    if (tables.length && pptSupports("1.8")) {
      for (var t = 0; t < tables.length; t++) {
        try {
          var table = tables[t].getTable();
          table.load("rowCount,columnCount");
          await context.sync();
          var cells = [];
          for (var row = 0; row < table.rowCount; row++) {
            for (var col = 0; col < table.columnCount; col++) {
              var cell = table.getCellOrNullObject(row, col);
              cell.load("text");
              cells.push(cell);
            }
          }
          await context.sync();
          cells.forEach(function (cell) {
            if (!cell.isNullObject && Core.isTranslatable(cell.text)) {
              targets.push({ text: cell.text, set: function (x) { cell.text = x; } });
            }
          });
        } catch (ignored) { /* skip this table */ }
      }
    }
  }

  async function collectPowerPointTargets(context, scope) {
    var note = "";
    var targets = [];
    var slides = null;

    if (scope === "selection" && pptSupports("1.5")) {
      var selShapes = context.presentation.getSelectedShapes();
      selShapes.load("items/type");
      var selSlides = context.presentation.getSelectedSlides();
      selSlides.load("items");
      await context.sync();
      if (selShapes.items.length) {
        await collectFromShapes(context, selShapes.items, targets);
        return { targets: targets, note: note };
      }
      if (selSlides.items.length) {
        slides = selSlides.items;
      }
    } else if (scope === "selection") {
      note = "This version of PowerPoint can't tell what is selected, so the whole presentation was translated.";
    }

    if (!slides) {
      var all = context.presentation.slides;
      all.load("items");
      await context.sync();
      slides = all.items;
      if (scope === "selection" && !note) note = "Nothing was selected, so the whole presentation was translated.";
    }

    var shapeLists = slides.map(function (slide) {
      var s = slide.shapes;
      s.load("items/type");
      return s;
    });
    await context.sync();
    for (var i = 0; i < shapeLists.length; i++) {
      await collectFromShapes(context, shapeLists[i].items, targets);
    }
    return { targets: targets, note: note };
  }

  async function runPowerPoint(scope, settings, from, to, onProgress) {
    if (!pptSupports("1.4")) {
      throw new Error("Your version of PowerPoint is too old for this add-in. Please update Office (it needs PowerPoint API 1.4 or newer).");
    }
    return PowerPoint.run(async function (context) {
      var c = await collectPowerPointTargets(context, scope);
      var changed = await translateTargets(c.targets, settings, from, to, onProgress, function () { return context.sync(); });
      return { changed: changed, note: c.note, unit: "text box" };
    });
  }

  // ---------- Settings ----------

  function loadSettings() {
    try {
      return Object.assign({ provider: "microsoft", apiKey: "", region: "", target: "", source: "" },
        JSON.parse(root.localStorage.getItem(SETTINGS_KEY) || "{}"));
    } catch (e) {
      return { provider: "microsoft", apiKey: "", region: "", target: "", source: "" };
    }
  }

  function saveSettings(s) {
    root.localStorage.setItem(SETTINGS_KEY, JSON.stringify(s));
  }

  // ---------- Screen ----------

  function $(id) { return document.getElementById(id); }

  function setStatus(el, text, kind) {
    el.textContent = text;
    el.className = kind || "";
  }

  async function fillLanguages(settings) {
    var langs = await Core.fetchLanguages(settings);
    var target = $("target-lang");
    var source = $("source-lang");
    target.innerHTML = "";
    while (source.options.length > 1) source.remove(1);
    langs.forEach(function (l) {
      target.add(new Option(l[1], l[0]));
      source.add(new Option(l[1], l[0]));
    });
    target.value = settings.target || "en";
    if (!target.value && target.options.length) target.selectedIndex = 0;
    source.value = settings.source || "";
  }

  function showProgress(done, total) {
    $("progress").classList.remove("hidden");
    var pct = total ? Math.round((done / total) * 100) : 0;
    $("progress-fill").style.width = pct + "%";
    $("progress-text").textContent = "Translated " + done + " of " + total + " pieces of text";
  }

  async function onTranslate() {
    var settings = loadSettings();
    var status = $("status");
    if (!settings.apiKey) {
      $("settings").open = true;
      setStatus(status, "First paste your translation key in Settings below and press Save.", "error");
      return;
    }
    var to = $("target-lang").value;
    var from = $("source-lang").value;
    var scope = document.querySelector('input[name="scope"]:checked').value;
    settings.target = to;
    settings.source = from;
    saveSettings(settings);

    var btn = $("translate-btn");
    btn.disabled = true;
    btn.textContent = "Translating...";
    setStatus(status, "Reading the text...");
    $("progress-fill").style.width = "0";

    try {
      var host = Office.context.host;
      var result;
      if (host === Office.HostType.Word) {
        result = await runWord(scope, settings, from, to, showProgress);
      } else if (host === Office.HostType.PowerPoint) {
        result = await runPowerPoint(scope, settings, from, to, showProgress);
      } else {
        throw new Error("This add-in works in Word and PowerPoint.");
      }
      var msg = result.changed
        ? "Done. Translated " + result.changed + " " + result.unit + (result.changed === 1 ? "" : "s") + "."
        : "There was no text to translate here.";
      if (result.note) msg += "\n" + result.note;
      setStatus(status, msg, result.changed ? "ok" : "");
    } catch (e) {
      setStatus(status, (e && e.message) || String(e), "error");
    } finally {
      btn.disabled = false;
      btn.textContent = "Translate";
      $("progress").classList.add("hidden");
    }
  }

  function updateRegionVisibility() {
    $("region-field").style.display = $("provider").value === "microsoft" ? "" : "none";
  }

  async function onSaveSettings() {
    var s = loadSettings();
    var providerChanged = s.provider !== $("provider").value;
    s.provider = $("provider").value;
    s.apiKey = $("api-key").value.trim();
    s.region = $("region").value.trim();
    saveSettings(s);
    setStatus($("settings-status"), "Saved.", "ok");
    if (providerChanged || s.provider === "google") await fillLanguages(s);
    if (s.apiKey) $("settings").open = false;
  }

  function start() {
    var s = loadSettings();
    $("provider").value = s.provider;
    $("api-key").value = s.apiKey;
    $("region").value = s.region;
    updateRegionVisibility();
    if (!s.apiKey) $("settings").open = true;
    if (Office.context.host === Office.HostType.PowerPoint) {
      $("scope-all-label").textContent = "The whole presentation";
    } else {
      $("scope-all-label").textContent = "The whole document";
    }
    $("provider").addEventListener("change", updateRegionVisibility);
    $("save-settings").addEventListener("click", onSaveSettings);
    $("translate-btn").addEventListener("click", onTranslate);
    fillLanguages(s);
  }

  if (typeof Office !== "undefined" && typeof document !== "undefined") {
    Office.onReady(function () { start(); });
  }

  // For tests.
  if (typeof module !== "undefined" && module.exports) {
    module.exports = {
      stringsToTranslate: stringsToTranslate,
      rebuild: rebuild,
      translateTargets: translateTargets,
      collectWordTargets: collectWordTargets,
      collectPowerPointTargets: collectPowerPointTargets,
    };
  }
})(typeof window !== "undefined" ? window : globalThis);

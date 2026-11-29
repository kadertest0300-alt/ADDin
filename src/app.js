/* DocKit – Taskpane-Logik (Office.js, ohne Build-Schritt) */
(function () {
  "use strict";

  const H = window.StyleCheck;
  const $ = (s) => document.querySelector(s);
  const $$ = (s) => Array.from(document.querySelectorAll(s));

  const TEXT_MARK = "TEXTTEIL"; // Marke aus der Vorlage: "[TEXTTEIL – …]"
  const BIB_MARK = "LITERATURVERZEICHNIS"; // "[LITERATURVERZEICHNIS – …]"
  const FN_RE = /⟦fn:(\d+)⟧/;
  const SAFE_RULES = new Set(["unicode", "st-artefakt", "leerzeichen", "anfuehrung", "gerade-anf", "dezimal", "apostroph", "geviert"]);
  const TEXT_WIDTH_PT = 425; // 21 cm − 3,5 − 2,5 = 15 cm
  const STORE_KEY = "dockit-import-v1";
  const PREFS_KEY = "dockit-prefs-v1";

  const state = {
    inWord: false,
    caps: { api13: false, api15: false, footnotes: false, fields: null, styles: new Set() },
    data: null, // Import-JSON
    sectionUi: {}, // id -> {checked, number, author}
    inserted: {}, // aus Dokumenteinstellungen: key -> {by, at}
    tracked: [], // Absatz-Objekte der letzten Analyse
    findings: [],
  };

  // ------------------------------------------------------------------ Hilfen
  const safe = (fn, fallback) => { try { return fn(); } catch (e) { return fallback; } };
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  function log(msg, cls) {
    const li = document.createElement("li");
    li.textContent = msg;
    if (cls) li.className = cls;
    $("#log").appendChild(li);
    li.scrollIntoView({ block: "nearest" });
  }
  function progress(frac) {
    const bar = $("#progress");
    bar.hidden = frac === null;
    if (frac !== null) bar.firstElementChild.style.width = Math.round(frac * 100) + "%";
  }
  function sectionKey(s) { return `${s.number}|${s.title}`.slice(0, 120); }
  function cleanFootnote(text, fix) {
    let t = String(text || "").trim();
    if (fix) t = t.replace(/APPX_[A-Z,]+_/g, "");
    return t;
  }
  function stripFn(text) { return String(text).replace(/⟦fn:\d+⟧/g, ""); }
  function prefs() { return safe(() => JSON.parse(localStorage.getItem(PREFS_KEY)) || {}, {}); }
  function savePrefs() {
    const p = { authorA: $("#authorA").value, authorB: $("#authorB").value };
    safe(() => localStorage.setItem(PREFS_KEY, JSON.stringify(p)));
  }

  // ------------------------------------------------------------------ Start
  function onReady(info) {
    state.inWord = !!info && typeof Office !== "undefined" && info.host === Office.HostType.Word;
    const pill = $("#hostPill");
    if (state.inWord) {
      const req = Office.context.requirements;
      state.caps.api13 = req.isSetSupported("WordApi", "1.3");
      state.caps.api15 = req.isSetSupported("WordApi", "1.5");
      state.caps.footnotes = state.caps.api15;
      pill.textContent = state.caps.api15 ? "Word verbunden" : "Word (eingeschränkt)";
      pill.className = "pill " + (state.caps.api15 ? "ok" : "warn");
      loadInsertedStatus();
      probeStyles();
    } else {
      document.body.classList.add("testmode");
      pill.textContent = "Testmodus";
      pill.className = "pill warn";
      $("#hScope").value = "selection";
    }
    initUi();
  }
  // office.js fehlt (offline/Browser-Test) -> direkt im Testmodus starten
  if (typeof Office === "undefined") document.addEventListener("DOMContentLoaded", () => onReady(null));
  else Office.onReady(onReady);

  function initUi() {
    // Tabs
    $$(".tabs button").forEach((b) =>
      b.addEventListener("click", () => {
        $$(".tabs button").forEach((x) => x.setAttribute("aria-selected", String(x === b)));
        $$(".panel").forEach((p) => (p.hidden = p.id !== "tab-" + b.dataset.tab));
      })
    );
    const p = prefs();
    if (p.authorA) $("#authorA").value = p.authorA;
    if (p.authorB) $("#authorB").value = p.authorB;
    $("#authorA").addEventListener("change", () => { savePrefs(); renderSections(); });
    $("#authorB").addEventListener("change", () => { savePrefs(); renderSections(); });

    $("#fileInput").addEventListener("change", onFile);
    $("#selAll").addEventListener("click", () => setAll(true));
    $("#selNone").addEventListener("click", () => setAll(false));
    $("#btnInsert").addEventListener("click", () => guarded($("#btnInsert"), insertSelected));
    $("#btnBib").addEventListener("click", () => guarded($("#btnBib"), insertBibliography));
    $("#btnAnalyze").addEventListener("click", () => guarded($("#btnAnalyze"), analyze));
    $("#btnSafeFix").addEventListener("click", () => guarded($("#btnSafeFix"), applySafeFixes));
    $("#btnStyles").addEventListener("click", () => guarded($("#btnStyles"), setRhStyles));
    $("#btnReset").addEventListener("click", () => guarded($("#btnReset"), resetSelection));
    $("#btnCheck").addEventListener("click", () => guarded($("#btnCheck"), checkFormalia));

    const stored = safe(() => localStorage.getItem(STORE_KEY), null);
    if (stored) safe(() => useData(JSON.parse(stored), "(zuletzt geöffnet)"));
  }

  async function guarded(btn, fn) {
    btn.disabled = true;
    try {
      await fn();
    } catch (e) {
      console.error(e);
      const msg = (e && (e.debugInfo && e.debugInfo.message)) || (e && e.message) || String(e);
      log("Fehler: " + msg, "err");
      alertInPane(msg);
    } finally {
      btn.disabled = false;
      if (btn.id === "btnInsert" || btn.id === "btnBib") btn.disabled = !state.data;
    }
  }
  function alertInPane(msg) {
    const active = $$(".panel").find((p) => !p.hidden);
    const div = document.createElement("div");
    div.className = "note";
    div.innerHTML = "<b>Das hat nicht geklappt</b>" + esc(msg);
    active.prepend(div);
    setTimeout(() => div.remove(), 9000);
  }

  // ------------------------------------------------------------------ Import-Datei
  function onFile(ev) {
    const file = ev.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const data = JSON.parse(reader.result);
        if (!data.sections || !data.footnotes) throw new Error("Keine gültige Import-Datei (sections/footnotes fehlen).");
        useData(data, file.name);
        safe(() => localStorage.setItem(STORE_KEY, reader.result));
      } catch (e) {
        alertInPane(e.message);
      }
    };
    reader.readAsText(file, "utf-8");
  }

  function useData(data, label) {
    state.data = data;
    state.sectionUi = {};
    const nP = data.sections.reduce((s, x) => s + x.blocks.filter((b) => b.type === "p").length, 0);
    $("#fileInfo").innerHTML =
      `<b>${esc(data.meta && data.meta.title ? data.meta.title : data.source || "Import")}</b><br>` +
      `${esc(label)} · ${data.sections.length} Abschnitte · ${nP} Absätze · ${Object.keys(data.footnotes).length} Fußnoten`;
    for (const s of data.sections) {
      state.sectionUi[s.id] = { checked: s.kind === "body", number: s.number, author: "" };
    }
    renderSections();
    $("#btnInsert").disabled = false;
    $("#btnBib").disabled = !data.sections.some((s) => s.kind === "bibliography");
  }

  function renderSections() {
    const list = $("#sectionList");
    if (!state.data) return;
    const a = $("#authorA").value || "A";
    const b = $("#authorB").value || "B";
    list.innerHTML = "";
    for (const s of state.data.sections) {
      if (s.kind === "bibliography") continue;
      const ui = state.sectionUi[s.id];
      const count = (t) => s.blocks.filter((x) => x.type === t).length;
      const fns = s.blocks.reduce((n, x) => n + ((x.text || "").match(/⟦fn:/g) || []).length, 0);
      const done = state.inserted[sectionKey(s)];
      const shaky = s.blocks.some((x) => x.type === "table" && x.header && x.header.length && x.rows.some((r) => r.length !== x.header.length));
      const li = document.createElement("li");
      li.className = s.level > 1 ? "lvl2" : "";
      li.innerHTML = `
        <input type="checkbox" ${ui.checked ? "checked" : ""} aria-label="auswählen">
        <input type="text" value="${esc(ui.number)}" aria-label="Kapitelnummer" title="Kapitelnummer (an eure Gliederung anpassen)">
        <div>
          <div class="title">${esc(s.title)}</div>
          <div class="meta">
            <select aria-label="Verfasser">
              <option value="">Verfasser –</option>
              <option value="A" ${ui.author === "A" ? "selected" : ""}>${esc(a)}</option>
              <option value="B" ${ui.author === "B" ? "selected" : ""}>${esc(b)}</option>
            </select>
            <span class="tag">${count("p")} ¶</span>
            ${count("table") ? `<span class="tag">${count("table")} Tab.</span>` : ""}
            ${count("figure") ? `<span class="tag">${count("figure")} Abb.</span>` : ""}
            ${fns ? `<span class="tag">${fns} Fn.</span>` : ""}
            ${shaky ? `<span class="tag warn" title="Tabellenzeilen nach dem Einfügen kurz prüfen">Tabelle prüfen</span>` : ""}
            ${done ? `<span class="tag done" title="${esc(done.at)}">eingefügt${done.by ? " · " + esc(done.by) : ""}</span>` : ""}
          </div>
        </div>`;
      const [cb, num] = li.querySelectorAll("input");
      cb.addEventListener("change", () => { ui.checked = cb.checked; updateCount(); });
      num.addEventListener("change", () => { ui.number = num.value.trim(); });
      li.querySelector("select").addEventListener("change", (e) => { ui.author = e.target.value; });
      list.appendChild(li);
    }
    updateCount();
  }
  function setAll(v) {
    for (const s of state.data ? state.data.sections : []) if (s.kind !== "bibliography") state.sectionUi[s.id].checked = v;
    renderSections();
  }
  function updateCount() {
    if (!state.data) return;
    const n = state.data.sections.filter((s) => s.kind !== "bibliography" && state.sectionUi[s.id].checked).length;
    $("#selCount").textContent = `${n} ausgewählt`;
  }

  // ------------------------------------------------------------------ Dokument-Status (gemeinsam sichtbar)
  function loadInsertedStatus() {
    state.inserted = safe(() => Office.context.document.settings.get("dkInserted") || {}, {});
  }
  function saveInsertedStatus() {
    return new Promise((res) => {
      try {
        Office.context.document.settings.set("dkInserted", state.inserted);
        Office.context.document.settings.saveAsync(() => res());
      } catch (e) {
        res();
      }
    });
  }

  // ------------------------------------------------------------------ Fähigkeiten prüfen
  async function probeStyles() {
    if (!state.caps.api15) return;
    try {
      await Word.run(async (ctx) => {
        const styles = ctx.document.getStyles();
        styles.load("items/nameLocal");
        await ctx.sync();
        state.caps.styles = new Set(styles.items.map((s) => s.nameLocal));
      });
    } catch (e) {
      console.warn("Formatvorlagen nicht lesbar", e);
    }
  }

  /** Testet einmalig, ob SEQ-Felder (für Abbildungs-/Tabellenverzeichnis) eingefügt werden können. */
  async function probeFields() {
    if (state.caps.fields !== null) return state.caps.fields;
    if (!state.caps.api15) return (state.caps.fields = false);
    try {
      await Word.run(async (ctx) => {
        const p = ctx.document.body.insertParagraph("DKPROBE ", "End");
        p.getRange("End").insertField("End", Word.FieldType.seq, "DKProbe \\* ARABIC", true);
        await ctx.sync();
        p.delete();
        await ctx.sync();
      });
      state.caps.fields = true;
    } catch (e) {
      state.caps.fields = false;
      await safe(() => Word.run(async (ctx) => {
        const last = ctx.document.body.paragraphs.getLast();
        last.load("text");
        await ctx.sync();
        if (last.text.startsWith("DKPROBE")) { last.delete(); await ctx.sync(); }
      }), null);
    }
    return state.caps.fields;
  }

  const BI = () => Word.BuiltInStyleName || Word.Style;
  function applyStyle(p, kind) {
    const bi = BI();
    switch (kind) {
      case "h1": p.styleBuiltIn = bi.heading1; break;
      case "h2": p.styleBuiltIn = bi.heading2; break;
      case "h3": p.styleBuiltIn = bi.heading3; break;
      case "caption": p.styleBuiltIn = bi.caption; break;
      case "note":
        if (state.caps.styles.has("Quellenangabe")) p.style = "Quellenangabe";
        else { p.styleBuiltIn = bi.normal; p.font.size = 10; p.lineSpacing = 12; p.alignment = "Left"; }
        break;
      case "bib":
        if (state.caps.styles.has("Literatur")) p.style = "Literatur";
        else { p.styleBuiltIn = bi.normal; p.leftIndent = 28; p.firstLineIndent = -28; p.alignment = "Left"; }
        break;
      default: p.styleBuiltIn = bi.normal;
    }
  }

  // ------------------------------------------------------------------ Einfügen
  function opts() {
    return {
      footnotes: $("#optFootnotes").checked && state.caps.footnotes,
      tables: $("#optTables").checked,
      figures: $("#optFigures").checked,
      fix: $("#optFixArtifacts").checked,
      notes: $("#optNotes").value,
      target: $("#optTarget").value,
      authorTag: $("#optAuthorTag").checked,
      names: { A: $("#authorA").value.trim(), B: $("#authorB").value.trim() },
    };
  }

  /** Schreibt Text mit ⟦fn:N⟧-Platzhaltern in einen Absatz; Fußnoten werden echte Word-Fußnoten. */
  function writeRich(p, text, o) {
    const parts = String(text).split(/⟦fn:(\d+)⟧/);
    if (parts[0]) p.insertText(parts[0], "End");
    for (let i = 1; i < parts.length; i += 2) {
      const raw = state.data.footnotes[parts[i]];
      const fn = cleanFootnote(raw === undefined ? `[Fußnote ${parts[i]} fehlt im Import]` : raw, o.fix);
      if (o.footnotes) p.getRange("End").insertFootnote(fn);
      else p.insertText(` [Fn. ${parts[i]}: ${fn}]`, "End");
      if (parts[i + 1]) p.insertText(parts[i + 1], "End");
    }
  }

  function addParagraph(after, kind, text, o) {
    const p = after.insertParagraph("", "After");
    applyStyle(p, kind);
    if (kind === "p" || kind === "note" || kind === "bib") {
      p.font.bold = false; p.font.italic = false;
    }
    writeRich(p, text, o);
    return p;
  }

  function splitCaption(caption) {
    const m = /^(Abbildung|Tabelle)\s+(\d+)\s*:\s*(.*)$/.exec(caption || "");
    return m ? { kind: m[1], num: m[2], title: m[3] } : null;
  }

  function addCaption(after, caption, o, useFields) {
    const c = splitCaption(caption);
    const p = after.insertParagraph("", "After");
    applyStyle(p, "caption");
    if (!c) { p.insertText(caption, "End"); return p; }
    p.insertText(c.kind + " ", "End");
    if (useFields) p.getRange("End").insertField("End", Word.FieldType.seq, `${c.kind} \\* ARABIC`, true);
    else p.insertText(c.num, "End");
    p.insertText(": " + stripFn(c.title), "End");
    return p;
  }

  function addNotes(after, block, o) {
    let cur = after;
    for (const n of block.notes || []) {
      const isQuelle = /^Quelle:/.test(n);
      if (o.notes === "keine" || (o.notes === "quelle" && !isQuelle)) continue;
      cur = addParagraph(cur, "note", n, o);
    }
    return cur;
  }

  function addTable(after, block, o, tablesOut) {
    const header = block.header && block.header.some(Boolean) ? block.header : null;
    let rows = (header ? [header] : []).concat(block.rows || []);
    if (!rows.length) return after;
    const ncol = Math.max(...rows.map((r) => r.length));
    rows = rows.map((r) => Array.from({ length: ncol }, (_, i) => stripFn(r[i] || "")));
    // Tabelle direkt nach Tabelle: Word braucht einen Absatz dazwischen
    if (after._dkTable) { after = after.insertParagraph("", "After"); applyStyle(after, "p"); }
    const t = after.insertTable(rows.length, ncol, "After", rows);
    t._dkTable = true;
    if (header) t.headerRowCount = 1;
    t.font.name = "Times New Roman";
    t.font.size = 10;
    t.font.bold = false;
    t.font.italic = false;
    for (const loc of ["Left", "Right", "InsideVertical", "InsideHorizontal"]) t.getBorder(loc).type = "None";
    for (const loc of ["Top", "Bottom"]) { const b = t.getBorder(loc); b.type = "Single"; b.color = "#000000"; b.width = 1; }
    if (header) {
      const hr = t.rows.getFirst();
      hr.font.bold = true;
      const hb = hr.getBorder("Bottom"); hb.type = "Single"; hb.color = "#000000"; hb.width = 0.5;
    }
    tablesOut.push(t);
    return t;
  }

  function addFigure(after, block) {
    const p = after.insertParagraph("", "After");
    applyStyle(p, "p");
    p.alignment = "Centered";
    const b64 = String(block.image || "").replace(/^data:image\/\w+;base64,/, "");
    const pic = p.insertInlinePictureFromBase64(b64, "Start");
    let w = block.width_pt || 400, h = block.height_pt || 250;
    if (w > TEXT_WIDTH_PT) { h = (h * TEXT_WIDTH_PT) / w; w = TEXT_WIDTH_PT; }
    pic.lockAspectRatio = true;
    pic.width = w;
    pic.height = h;
    return p;
  }

  /** Nach dem Sync: Tabellenabsätze einzeilig und linksbündig setzen. */
  async function tidyTables(ctx, tables) {
    if (!tables.length) return;
    const all = tables.map((t) => { const ps = t.getRange("Whole").paragraphs; ps.load("items"); return ps; });
    await ctx.sync();
    for (const ps of all) {
      for (const p of ps.items) {
        if (state.caps.styles.has("Tabelleninhalt")) p.style = "Tabelleninhalt";
        p.lineSpacing = 12; p.spaceAfter = 2; p.spaceBefore = 2; p.alignment = "Left"; p.firstLineIndent = 0;
      }
    }
    tables.length = 0;
  }

  async function findAnchor(ctx, mark, o) {
    if (o.target === "marker") {
      const res = ctx.document.body.search(mark, { matchCase: true });
      res.load("items");
      await ctx.sync();
      if (res.items.length) {
        const p = res.items[0].paragraphs.getFirst();
        return { anchor: p, marker: p };
      }
      log(`Marke „${mark}“ nicht gefunden – füge an der Cursorposition ein.`);
    }
    return { anchor: ctx.document.getSelection().paragraphs.getLast(), marker: null };
  }

  async function insertSelected() {
    if (!state.inWord) throw new Error("Einfügen geht nur in Word. Öffne das Add-in in Word Online.");
    const o = opts();
    const chosen = state.data.sections.filter((s) => s.kind !== "bibliography" && state.sectionUi[s.id].checked);
    if (!chosen.length) throw new Error("Keine Abschnitte ausgewählt.");
    if ($("#optFootnotes").checked && !state.caps.footnotes) log("Diese Word-Version kann keine Fußnoten per Add-in setzen – sie werden als [Fn. …] in den Text geschrieben.");
    const useFields = await probeFields();
    if (!useFields) log("Nummernfelder nicht verfügbar – Beschriftungen bekommen feste Nummern.");
    $("#log").innerHTML = "";
    progress(0);

    const total = chosen.reduce((n, s) => n + s.blocks.length + 1, 0);
    let doneUnits = 0;

    await Word.run(async (ctx) => {
      const { anchor, marker } = await findAnchor(ctx, TEXT_MARK, o);
      let cur = anchor;
      const tables = [];
      for (const s of chosen) {
        const ui = state.sectionUi[s.id];
        const name = ui.author ? o.names[ui.author] : "";
        const head = [ui.number, s.title].filter(Boolean).join(" ") + (o.authorTag && name ? ` (${name})` : "");
        cur = addParagraph(cur, s.level === 1 ? "h1" : s.level === 2 ? "h2" : "h3", head, { ...o, footnotes: false });

        for (const b of s.blocks) {
          if (b.type === "p" || b.type === "note") {
            cur = addParagraph(cur, b.type === "note" ? "note" : "p", b.text, o);
          } else if (b.type === "table" && o.tables) {
            if (b.caption) cur = addCaption(cur, b.caption, o, useFields);
            cur = addTable(cur, b, o, tables);
            cur = addNotes(cur, b, o);
          } else if (b.type === "figure" && o.figures) {
            // Abbildung: Bild, darunter Beschriftung und Quelle
            cur = addFigure(cur, b);
            if (b.caption) cur = addCaption(cur, b.caption, o, useFields);
            cur = addNotes(cur, b, o);
          }
          doneUnits++;
        }
        doneUnits++;
        await ctx.sync();
        await tidyTables(ctx, tables);
        state.inserted[sectionKey(s)] = { by: name || "", at: new Date().toLocaleString("de-DE") };
        progress(doneUnits / total);
        log(`✓ ${head}`, "ok");
      }
      if (marker) { marker.delete(); }
      await ctx.sync();
    });
    await saveInsertedStatus();
    renderSections();
    progress(1);
    log("Fertig. Inhaltsverzeichnis und Verzeichnisse: Verweise → Aktualisieren.", "ok");
  }

  async function insertBibliography() {
    if (!state.inWord) throw new Error("Einfügen geht nur in Word.");
    const o = opts();
    const bib = state.data.sections.find((s) => s.kind === "bibliography");
    if (!bib) throw new Error("Im Import ist kein Literaturverzeichnis enthalten.");
    await Word.run(async (ctx) => {
      const { anchor, marker } = await findAnchor(ctx, BIB_MARK, o);
      let cur = anchor;
      for (const b of bib.blocks) cur = addParagraph(cur, "bib", b.text, { ...o, footnotes: false });
      if (marker) marker.delete();
      await ctx.sync();
    });
    log(`✓ Literaturverzeichnis (${bib.blocks.length} Einträge). Format „Name, Vorname (Jahr), Titel, Ort: Verlag. URL“ bitte prüfen.`, "ok");
  }

  // ------------------------------------------------------------------ Stilprüfung
  async function collectParagraphs(scope, withFootnotes) {
    const out = []; // {text, ref}
    await Word.run(async (ctx) => {
      for (const p of state.tracked) safe(() => ctx.trackedObjects.remove(p));
      state.tracked = [];
      const src = scope === "document" ? ctx.document.body.paragraphs : ctx.document.getSelection().paragraphs;
      src.load("items/text,items/styleBuiltIn,items/tableNestingLevel");
      let notes = null;
      if (scope === "document" && withFootnotes && state.caps.api15) {
        notes = ctx.document.body.footnotes;
        notes.load("items");
      }
      await ctx.sync();
      const skip = new Set(["Heading1", "Heading2", "Heading3", "Toc1", "Toc2", "Toc3", "Caption", "Title"]);
      for (const p of src.items) {
        if (!p.text.trim() || skip.has(p.styleBuiltIn) || p.tableNestingLevel > 0) continue;
        ctx.trackedObjects.add(p);
        state.tracked.push(p);
        out.push({ text: p.text, ref: p, where: "Text" });
      }
      if (notes) {
        const bodies = notes.items.map((n) => { const ps = n.body.paragraphs; ps.load("items/text"); return ps; });
        await ctx.sync();
        bodies.forEach((ps, i) => ps.items.forEach((p) => {
          if (!p.text.trim()) return;
          ctx.trackedObjects.add(p);
          state.tracked.push(p);
          out.push({ text: p.text, ref: p, where: `Fußnote ${i + 1}` });
        }));
      }
      await ctx.sync();
    });
    return out;
  }

  async function analyze() {
    const mode = $("#hMode").value;
    const withRhythm = $("#hRhythm").checked;
    let paras;
    if (state.inWord) {
      paras = await collectParagraphs($("#hScope").value, $("#hFootnotes").checked);
      if (!paras.length) throw new Error($("#hScope").value === "selection" ? "Nichts markiert. Markiere eine Passage oder wähle „Ganzes Dokument“." : "Das Dokument enthält keinen Fließtext.");
    } else {
      const t = $("#testText").value.trim();
      if (!t) throw new Error("Testmodus: Text in das Feld einfügen.");
      paras = t.split(/\n\s*\n/).map((x) => ({ text: x.replace(/\s*\n\s*/g, " "), ref: null, where: "Text" }));
    }
    const textParas = paras.filter((p) => p.where === "Text").map((p) => p.text);
    const res = H.analyze(paras.map((p) => p.text), { mode, rhythm: false });
    const rh = withRhythm ? H.rhythm(textParas) : null;
    state.findings = res.findings.map((f) => ({
      ...f,
      where: paras[f.paragraph].where,
      occurrence: countBefore(paras[f.paragraph].text, f.match, f.index),
      status: "open",
    }));
    renderSummary(res, rh, paras.length);
    renderFindings();
  }

  function countBefore(text, needle, idx) {
    let n = 0, i = text.indexOf(needle);
    while (i !== -1 && i < idx) { n++; i = text.indexOf(needle, i + 1); }
    return n;
  }

  function renderSummary(res, rh, nParas) {
    const box = $("#hSummary");
    box.hidden = false;
    const high = res.findings.filter((f) => f.severity === "high").length;
    const med = res.findings.filter((f) => f.severity === "medium").length;
    let html = `<h2>Ergebnis</h2><div class="stats">
      <div class="stat"><b>${res.words}</b><span>Wörter · ${nParas} Absätze</span></div>
      <div class="stat"><b style="color:var(--high)">${high}</b><span>deutliche Muster</span></div>
      <div class="stat"><b style="color:var(--medium)">${med}</b><span>Stil-Hinweise</span></div></div>`;
    if (rh && rh.sentences) {
      const max = Math.max(...rh.lengths, 1);
      const bars = rh.lengths.slice(0, 120).map((l) => `<i style="height:${Math.max(4, (l / max) * 100)}%" title="${l} Wörter"></i>`).join("");
      html += `<div class="muted small">Satzlängen (${rh.sentences} Sätze, Ø ${String(rh.meanLength).replace(".", ",")} Wörter, Streuung ${String(rh.cv).replace(".", ",")})</div>
        <div class="bars" aria-label="Satzlängen">${bars}</div>`;
      for (const n of rh.notes) html += `<div class="note"><b>${esc(n.label)} <span class="nr">Muster ${n.n}</span></b>${esc(n.hint)}</div>`;
      if (!rh.notes.length) html += `<div class="muted small">Satzrhythmus unauffällig.</div>`;
    }
    if (!res.findings.length && (!rh || !rh.notes.length)) html += `<p>Keine auffälligen Muster gefunden.</p>`;
    box.innerHTML = html;
  }

  function renderFindings() {
    const card = $("#hFindingsCard");
    const list = $("#hFindings");
    card.hidden = !state.findings.length;
    $("#hFindingsTitle").textContent = `Fundstellen (${state.findings.length})`;
    list.innerHTML = "";
    state.findings.forEach((f, i) => {
      const li = document.createElement("li");
      li.className = `finding ${f.severity}${f.status !== "open" ? " done" : ""}`;
      const pre = f.context.slice(0, f.context.indexOf(f.match));
      const post = f.context.slice(f.context.indexOf(f.match) + f.match.length);
      const shown = f.match.trim() ? f.match : f.match.replace(/ /g, "␣");
      const canReplace = f.replacement !== null && state.inWord && f.match.length <= 250;
      const replLabel = f.replacement === "" ? "Streichen" : `Ersetzen: „${esc(f.replacement)}“`;
      li.innerHTML = `
        <div class="head"><span>${esc(f.label)}</span><span class="nr">${esc(f.where)} · Muster ${f.pattern}</span></div>
        <div class="ctx">…${esc(pre)}<mark>${esc(shown)}</mark>${esc(post)}…</div>
        <div class="hint">${esc(f.hint)}${f.suggestion ? ` <b>Vorschlag:</b> ${esc(f.suggestion)}` : ""}</div>
        <div class="actions">
          ${state.inWord ? `<button class="btn small secondary" data-act="show">Zeigen</button>` : ""}
          ${canReplace && f.status === "open" ? `<button class="btn small secondary" data-act="replace">${replLabel}</button>` : ""}
          ${f.status === "open" ? `<button class="btn small secondary" data-act="ignore">Ignorieren</button>` : `<span class="muted small">${f.status === "fixed" ? "erledigt" : "ignoriert"}</span>`}
        </div>`;
      li.querySelectorAll("button").forEach((b) => b.addEventListener("click", () => guarded(b, () => act(i, b.dataset.act))));
      list.appendChild(li);
    });
  }

  async function locate(f, ctx) {
    const p = state.tracked[f.paragraph];
    const res = p.search(f.match, { matchCase: true });
    res.load("items");
    await ctx.sync();
    const r = res.items[f.occurrence] || res.items[0];
    if (!r) throw new Error("Fundstelle nicht mehr gefunden (Text wurde inzwischen geändert). Bitte neu prüfen.");
    return r;
  }

  async function act(i, what) {
    const f = state.findings[i];
    if (what === "ignore") { f.status = "ignored"; renderFindings(); return; }
    const p = state.tracked[f.paragraph];
    if (!p) throw new Error("Bitte neu prüfen.");
    await Word.run(p, async (ctx) => {
      const r = await locate(f, ctx);
      if (what === "show") r.select();
      if (what === "replace") { r.insertText(f.replacement, "Replace"); f.status = "fixed"; }
      await ctx.sync();
    });
    if (what === "replace") {
      // spätere Treffer im selben Absatz mit gleichem Text rutschen eine Position nach vorn
      for (const g of state.findings) if (g !== f && g.paragraph === f.paragraph && g.match === f.match && g.occurrence > f.occurrence && !f.replacement.includes(f.match)) g.occurrence--;
      renderFindings();
    }
  }

  async function applySafeFixes() {
    if (!state.inWord) {
      // Testmodus: im Textfeld anwenden
      let t = $("#testText").value;
      const todo = state.findings.filter((f) => f.status === "open" && SAFE_RULES.has(f.rule) && f.replacement !== null);
      for (const f of todo.sort((a, b) => b.index - a.index)) {
        const paras = t.split(/\n\s*\n/);
        const pt = paras[f.paragraph].replace(/\s*\n\s*/g, " ");
        paras[f.paragraph] = pt.slice(0, f.index) + f.replacement + pt.slice(f.index + f.match.length);
        t = paras.join("\n\n");
        f.status = "fixed";
      }
      $("#testText").value = t;
      renderFindings();
      return;
    }
    const todo = state.findings.filter((f) => f.status === "open" && SAFE_RULES.has(f.rule) && f.replacement !== null && f.match.length <= 250);
    if (!todo.length) { log("Keine sicheren Korrekturen offen."); return; }
    // pro Absatz von hinten nach vorn, damit Positionen stimmen
    todo.sort((a, b) => a.paragraph - b.paragraph || b.index - a.index);
    let fixed = 0;
    for (const f of todo) {
      try {
        await Word.run(state.tracked[f.paragraph], async (ctx) => {
          const r = await locate(f, ctx);
          r.insertText(f.replacement, "Replace");
          await ctx.sync();
        });
        f.status = "fixed";
        fixed++;
      } catch (e) {
        console.warn("übersprungen", f, e);
      }
    }
    renderFindings();
    alertOk(`${fixed} von ${todo.length} Korrekturen angewendet.`);
  }
  function alertOk(msg) {
    const div = document.createElement("div");
    div.className = "note";
    div.style.background = "var(--accent-soft)";
    div.textContent = msg;
    $("#hFindingsCard").prepend(div);
    setTimeout(() => div.remove(), 6000);
  }

  // ------------------------------------------------------------------ Format
  async function setRhStyles() {
    if (!state.inWord) throw new Error("Nur in Word verfügbar.");
    if (!state.caps.api15) throw new Error("Diese Word-Version erlaubt keine Änderung von Formatvorlagen (WordApi 1.5 fehlt). Nutzt die Vorlage.");
    const spec = [
      { names: ["Normal", "Standard"], font: 12, bold: false, align: "Justified", spacing: 18, after: 6 },
      { names: ["Heading 1", "Überschrift 1"], font: 16, bold: true, align: "Left", spacing: 18, after: 12, before: 18 },
      { names: ["Heading 2", "Überschrift 2"], font: 14, bold: true, align: "Left", spacing: 18, after: 6, before: 12 },
      { names: ["Heading 3", "Überschrift 3"], font: 12, bold: true, align: "Left", spacing: 18, after: 6, before: 12 },
      { names: ["Footnote Text", "Fußnotentext"], font: 10, bold: false, align: "Justified", spacing: 12, after: 0 },
      { names: ["Caption", "Beschriftung"], font: 11, bold: true, align: "Left", spacing: 12, after: 6, before: 12 },
    ];
    const done = [];
    await Word.run(async (ctx) => {
      const styles = ctx.document.getStyles();
      const found = spec.map((s) => s.names.map((n) => styles.getByNameOrNullObject(n)));
      found.flat().forEach((s) => s.load("isNullObject,nameLocal"));
      await ctx.sync();
      spec.forEach((s, i) => {
        const st = found[i].find((x) => !x.isNullObject);
        if (!st) return;
        st.font.name = "Times New Roman";
        st.font.size = s.font;
        st.font.bold = s.bold;
        st.font.italic = false;
        st.font.color = "#000000";
        st.paragraphFormat.alignment = s.align;
        st.paragraphFormat.lineSpacing = s.spacing;
        st.paragraphFormat.spaceAfter = s.after;
        if (s.before !== undefined) st.paragraphFormat.spaceBefore = s.before;
        done.push(st.nameLocal);
      });
      await ctx.sync();
    });
    alertInPaneOk(`Formatvorlagen gesetzt: ${done.join(", ")}. Seitenränder bitte über Layout → Seitenränder → Benutzerdefiniert (o 3,0 · u 2,0 · l 3,5 · r 2,5 cm).`);
  }
  function alertInPaneOk(msg) {
    const div = document.createElement("div");
    div.className = "note";
    div.style.background = "var(--accent-soft)";
    div.textContent = msg;
    $("#tab-format").prepend(div);
    setTimeout(() => div.remove(), 10000);
  }

  async function resetSelection() {
    if (!state.inWord) throw new Error("Nur in Word verfügbar.");
    await Word.run(async (ctx) => {
      const ps = ctx.document.getSelection().paragraphs;
      ps.load("items/styleBuiltIn,items/tableNestingLevel");
      await ctx.sync();
      const keep = new Set(["Heading1", "Heading2", "Heading3", "Caption", "FootnoteText"]);
      let n = 0;
      for (const p of ps.items) {
        if (keep.has(p.styleBuiltIn) || p.tableNestingLevel > 0) continue;
        p.styleBuiltIn = BI().normal;
        p.font.name = "Times New Roman"; p.font.size = 12; p.font.color = "#000000";
        p.font.bold = false; p.font.italic = false; p.font.underline = "None"; p.font.highlightColor = null;
        p.alignment = "Justified"; p.lineSpacing = 18; p.spaceAfter = 6; p.spaceBefore = 0;
        p.firstLineIndent = 0; p.leftIndent = 0; p.rightIndent = 0;
        n++;
      }
      await ctx.sync();
      alertInPaneOk(`${n} Absätze auf Fließtext gesetzt.`);
    });
  }

  async function checkFormalia() {
    if (!state.inWord) throw new Error("Nur in Word verfügbar.");
    const issues = [];
    const tagNeeded = $("#optAuthorTag").checked;
    const noTag = /^(Inhaltsverzeichnis|Übersicht der Bearbeitungsanteile|Abkürzungsverzeichnis|Abbildungsverzeichnis|Tabellenverzeichnis|Literaturverzeichnis|Anhang|Hilfsmittelverzeichnis|Eigenständigkeitserklärung)/;
    await Word.run(async (ctx) => {
      const ps = ctx.document.body.paragraphs;
      ps.load("items/text,items/styleBuiltIn,items/tableNestingLevel,items/font/name,items/font/size");
      await ctx.sync();
      let emptyRun = 0, h1 = 0, h2 = 0, started = false;
      ps.items.forEach((p, i) => {
        const t = p.text.trim();
        const sb = p.styleBuiltIn;
        if (/^1\s/.test(t) && sb === "Heading1") started = true;
        // Platzhalter und Marken
        const ph = t.match(/\[(?:TEXTTEIL|LITERATURVERZEICHNIS)[^\]]*\]|\[[^\]]*(?:eintragen|einfügen|Nachname)[^\]]*\]|⟦fn:\d+⟧|APPX_[A-Z,]+_|DKPROBE/);
        if (ph) issues.push({ i, sev: "high", label: "Offener Platzhalter", hint: ph[0] });
        // Leerzeilen
        if (!t && sb === "Normal" && p.tableNestingLevel === 0) { emptyRun++; if (emptyRun === 2 && started) issues.push({ i, sev: "low", label: "Mehrere Leerzeilen", hint: "Abstände über die Formatvorlage regeln statt mit Leerzeilen." }); }
        else emptyRun = 0;
        if (!t) return;
        // Schrift im Fließtext
        if (started && sb === "Normal" && p.tableNestingLevel === 0) {
          if (p.font.name && p.font.name !== "Times New Roman") issues.push({ i, sev: "medium", label: `Schriftart „${p.font.name || "gemischt"}“`, hint: t.slice(0, 80) });
          else if (p.font.name === "") issues.push({ i, sev: "medium", label: "Gemischte Schriftarten", hint: t.slice(0, 80) });
          if (p.font.size && p.font.size !== 12) issues.push({ i, sev: "medium", label: `Schriftgröße ${p.font.size} pt statt 12 pt`, hint: t.slice(0, 80) });
        }
        // Überschriften: Nummerierung und Verfasser
        if (sb === "Heading1" || sb === "Heading2") {
          const m = /^(\d+)(?:\.(\d+))?\s/.exec(t);
          if (m) {
            if (sb === "Heading1") { const n = +m[1]; if (h1 && n !== h1 + 1) issues.push({ i, sev: "medium", label: "Kapitelnummer springt", hint: `${h1} → ${n}` }); h1 = n; h2 = 0; }
            else { const n = +(m[2] || 0); if (+m[1] !== h1) issues.push({ i, sev: "medium", label: "Unterkapitel passt nicht zum Kapitel", hint: t.slice(0, 60) }); else if (h2 && n !== h2 + 1) issues.push({ i, sev: "medium", label: "Unterkapitel-Nummer springt", hint: `${h1}.${h2} → ${h1}.${n}` }); h2 = n; }
          }
          if (tagNeeded && started && !noTag.test(t) && !/\([^)]+\)\s*$/.test(t)) issues.push({ i, sev: "medium", label: "Verfasser fehlt", hint: t.slice(0, 80) });
        }
      });
    });
    const list = $("#fFindings");
    list.innerHTML = issues.length ? "" : `<li class="muted" style="margin-top:8px">Keine Abweichungen gefunden.</li>`;
    issues.slice(0, 200).forEach((x) => {
      const li = document.createElement("li");
      li.className = "finding " + x.sev;
      li.innerHTML = `<div class="head"><span>${esc(x.label)}</span></div><div class="ctx">${esc(x.hint)}</div>
        <div class="actions"><button class="btn small secondary">Zeigen</button></div>`;
      li.querySelector("button").addEventListener("click", (e) => guarded(e.target, () => Word.run(async (ctx) => {
        const ps = ctx.document.body.paragraphs; ps.load("items"); await ctx.sync();
        if (ps.items[x.i]) ps.items[x.i].select();
        await ctx.sync();
      })));
      list.appendChild(li);
    });
    if (issues.length > 200) list.insertAdjacentHTML("beforeend", `<li class="muted small">… und ${issues.length - 200} weitere.</li>`);
  }
})();

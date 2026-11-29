/*
 * Regelbasierte Stilprüfung deutscher Texte (Floskeln, Füllwörter, Typografie, Rhythmus).
 * Muster-Nummern beziehen sich auf einen internen Stilkatalog.
 * Kein Netzwerk: alles läuft lokal im Browser.
 *
 * Leitplanken aus dem Katalog:
 *  - Cluster zählen, nicht Einzelsignale. Weiche Stilmuster erst bei Häufung.
 *  - Fachsprache, Zitate und juristische Formulierungen nicht "verschlimmbessern".
 *  - Nie Inhalte erfinden: wo Konkretes fehlt, wird markiert, nicht ergänzt.
 */
(function (root) {
  "use strict";

  const L = "\\p{L}\\p{N}";
  const B = `(?<![${L}])`; // Wortanfang
  const E = `(?![${L}])`; // Wortende

  /** Hilfsfunktion: Wortliste -> Regex mit Unicode-Wortgrenzen */
  function words(list) {
    return new RegExp(B + "(?:" + list.join("|") + ")" + E, "giu");
  }

  // --------------------------------------------------------------- Regeln
  // severity: high | medium | low
  // cluster: Anzahl Treffer pro Absatz, ab der gemeldet wird (Standard 1)
  // formal: false = im Modus "Formal" (wissenschaftlich) nicht melden
  // replace: string | function(match, ...groups) -> string | null
  const RULES = [
    // --- Technik / Artefakte -------------------------------------------------
    {
      id: "unicode", n: 43, severity: "high", label: "Versteckte Unicode-Zeichen",
      re: /[​‌‍⁠﻿­‪-‮⁦-⁩]/gu,
      hint: "Unsichtbares Steuerzeichen (z. B. Zero-Width-Space). Entfernen.",
      replace: "",
    },
    {
      id: "st-artefakt", n: 24, severity: "high", label: "Generator-Platzhalter",
      re: /APPX_[A-Z,]+_|Hier Upload-Dokument[^.\n]*|⟦fn:\d+⟧/gu,
      hint: "Platzhalter aus dem Generator. „APPX_A_Anhang A“ wird zu „Anhang A“; Upload-Hinweise durch den echten Anhang ersetzen.",
      replace: (m) => (m.startsWith("APPX_") ? "" : null),
    },
    {
      id: "platzhalter", n: 21, severity: "high", label: "Platzhalter",
      re: /\[[^\]\n]{0,60}(?:einfügen|eintragen|Name|Datum|Quelle|TODO|Kapitel)[^\]\n]{0,60}\]|(?<![\p{L}])(?:TODO|TBD|XXX)(?![\p{L}])/giu,
      hint: "Platzhalter ist noch offen.",
    },
    {
      id: "chatbot", n: 18, severity: "high", label: "Dialog-Floskel",
      re: words([
        "ich hoffe,? (?:das|dies) hilft", "gerne helfe ich", "lass(?:en Sie)? mich wissen",
        "als KI(?:-Sprachmodell)?", "bis zu meinem letzten (?:Update|Wissensstand)", "natürlich!",
        "hier (?:ist|sind) (?:eine|ein|die)(?: \\p{L}+)? (?:Übersicht|Zusammenfassung)",
      ]),
      hint: "Gesprächsfloskel aus dem Chat. Streichen.",
    },
    {
      id: "leerzeichen", n: 50, severity: "low", label: "Leerzeichen",
      re: / {2,}| [,.;:!?](?=\s|$)/gu,
      hint: "Doppeltes Leerzeichen oder Leerzeichen vor Satzzeichen.",
      replace: (m) => (m.trim() === "" ? " " : m.trim()),
    },

    // --- Typografie ----------------------------------------------------------
    {
      id: "anfuehrung", n: 46, severity: "high", label: "Falsches Anführungszeichen",
      re: /„([^“”"\n]{1,300})[”"]/gu,
      hint: "Deutsche Anführungszeichen schließen mit “ (oben, 66).",
      replace: (m, inner) => "„" + inner + "“",
    },
    {
      id: "gerade-anf", n: 46, severity: "medium", label: "Gerade Anführungszeichen",
      re: /(?<![\p{L}\p{N}])"([^"\n]{1,200})"/gu,
      hint: "Gerade Zeichen \"…\" durch „…“ ersetzen.",
      replace: (m, inner) => "„" + inner + "“",
    },
    {
      id: "dezimal", n: 48, severity: "low", label: "Englisches Dezimalformat",
      re: /(?<![\d.])(\d+)\.(\d+)(?=\s?(?:%|Prozent|Mio\.?|Mrd\.?|Millionen|Milliarden|Euro|EUR|€|Stunden|h\b))/gu,
      hint: "Im Deutschen Dezimalkomma: 3,5 statt 3.5.",
      replace: (m, a, b) => a + "," + b,
    },
    {
      id: "apostroph", n: 49, severity: "medium", label: "Apostroph-Genitiv",
      re: /(?<![\p{L}])(\p{Lu}\p{Ll}+)['’]s(?![\p{L}])/gu,
      hint: "Deutscher Genitiv ohne Apostroph: „Peters“ statt „Peter's“.",
      replace: (m, name) => name + "s",
    },
    {
      id: "geviert", n: 16, severity: "low", label: "Geviertstrich",
      re: /\s?—\s?/gu,
      hint: "Im Deutschen Halbgeviertstrich mit Leerzeichen ( – ), besser oft Komma.",
      replace: " – ",
    },
    {
      id: "gedankenstrich", n: 16, severity: "medium", label: "Viele Gedankenstriche", cluster: 2,
      re: / – /gu,
      hint: "Mehrere Einschübe mit Gedankenstrich im Absatz. Einen davon in Komma, Klammer oder eigenen Satz umbauen.",
    },

    // --- Sprache und Tonfall -------------------------------------------------
    {
      id: "symbolik", n: 1, severity: "high", label: "Bedeutungs-Floskel",
      re: words([
        // Verbzweitstellung: "spielt das System eine zentrale Rolle" -> bis zu 6 Wörter dazwischen
        "spiel(?:t|en|te|ten) (?:[\\p{L}\\p{N}-]+ ){0,6}eine (?:\\p{L}+ )?(?:wichtige|zentrale|entscheidende|bedeutende|wesentliche|maßgebliche|große|tragende|Schlüssel)\\p{L}* Rolle",
        "eine (?:\\p{L}+ )?(?:wichtige|zentrale|entscheidende|bedeutende|wesentliche|maßgebliche|große|tragende) Rolle (?:[\\p{L}\\p{N}-]+ ){0,4}spiel(?:t|en|te|ten)",
        "ist ein (?:klarer |deutlicher )?Beweis für", "steht als Zeugnis für", "symbolisiert",
        "unterstreicht die (?:Bedeutung|Wichtigkeit|Relevanz)",
      ]),
      hint: "Sagt, dass etwas wichtig ist, statt was es bewirkt. Konkrete Wirkung nennen (z. B. „bestimmt die Wiederanlaufzeit“).",
    },
    {
      id: "werbung", n: 2, severity: "high", label: "Werbesprache",
      re: words(["einzigartig\\p{L}*", "faszinierend\\p{L}*", "atemberaubend\\p{L}*", "bahnbrechend\\p{L}*", "revolutionär\\p{L}*", "beispiellos\\p{L}*", "spektakulär\\p{L}*"]),
      hint: "Wertendes Werbewort. In Fachtexten streichen oder sachlich begründen.",
    },
    {
      id: "meta", n: 3, severity: "high", label: "Meta-Kommentar",
      re: words([
        "es ist (?:wichtig|bemerkenswert|erwähnenswert|hervorzuheben|festzuhalten),? (?:zu )?(?:bemerken|betonen|erwähnen|beachten|hervorzuheben|festzuhalten|dass)",
        "es (?:sollte|muss) (?:hervorgehoben|betont|erwähnt) werden",
        "es ist erwähnenswert", "es sei (?:darauf )?hingewiesen", "an dieser Stelle (?:sei|ist|muss) (?:\\p{L}+ )?(?:erwähnt|betont|angemerkt)",
        "keine (?:Diskussion|Betrachtung) wäre vollständig ohne",
      ]),
      hint: "Der Satz kommentiert sich selbst. Rahmen streichen und die Aussage direkt formulieren.",
    },
    {
      id: "konnektor", n: 4, severity: "high", label: "Mechanischer Übergang", cluster: 2,
      re: words(["darüber hinaus", "des Weiteren", "ferner", "überdies", "zudem", "außerdem", "ebenso", "gleichzeitig", "weiterhin"]),
      hint: "Mehrere Füll-Übergänge im Absatz. Höchstens einen behalten, sonst inhaltlich anknüpfen (Thema des Vorsatzes aufgreifen).",
      replace: "",
    },
    {
      id: "zusammenfassung", n: 5, severity: "high", label: "Zusammenfassungsmarker",
      re: words([
        "zusammenfassend (?:lässt sich|kann|ist|zeigt sich)", "abschließend (?:lässt sich|kann)",
        "insgesamt (?:zeigt sich|lässt sich|wird deutlich|ist festzuhalten)", "kurz gesagt", "alles in allem",
        "es lässt sich (?:somit|also|daher) festhalten",
      ]),
      hint: "Absatz fasst sich selbst zusammen. Außer im Fazit meist streichbar; die Aussage selbst stehen lassen.",
    },
    {
      id: "partizip", n: 10, severity: "high", label: "Partizip-I-Anhängsel",
      re: /,\s+(?:[\p{L}-]+\s+){0,5}(?:gewährleistend|ermöglichend|hervorhebend|unterstreichend|verdeutlichend|darstellend|zeigend|betonend|sicherstellend|fördernd)(?=[.;,])/giu,
      hint: "Nachgestelltes „…, X gewährleistend“. Als eigenen Satz oder mit „wodurch/sodass“ formulieren.",
    },
    {
      id: "autoritaet", n: 11, severity: "high", label: "Vage Autorität",
      re: words([
        "(?:Experten|Fachleute|Beobachter|Kritiker|Branchenberichte|Studien|Untersuchungen|Analysen) (?:zeigen|belegen|betonen|gehen davon aus|sind sich einig|argumentieren|deuten darauf hin)",
        "(?:manche|viele|einige) (?:argumentieren|meinen|sagen)", "es wird (?:oft |häufig |vielfach )?(?:gesagt|behauptet|angenommen)",
        "(?:Studien|Untersuchungen) haben gezeigt",
      ]),
      hint: "Wer genau? Mit konkreter Quelle und Fußnote belegen oder streichen.",
    },
    {
      id: "floskel-kern", n: 32, severity: "medium", label: "Autoritäts-Floskel",
      re: words(["im Kern", "in Wirklichkeit", "die eigentliche Frage ist", "letzten Endes", "unterm Strich", "am Ende des Tages"]),
      hint: "Rhetorischer Verstärker ohne Inhalt. Meist ersatzlos streichbar.",
    },
    {
      id: "signposting", n: 33, severity: "medium", label: "Ankündigung", formal: true,
      re: words(["schauen wir uns", "werfen wir einen (?:genaueren |näheren )?Blick", "lassen Sie uns", "hier ist,? was", "tauchen wir ein"]),
      hint: "Kündigt an, statt zu liefern. Direkt mit dem Inhalt beginnen.",
    },
    {
      id: "menschheit", n: 36, severity: "medium", label: "Seit-jeher-Eröffnung",
      re: words(["seit jeher", "schon immer", "seit Anbeginn", "seit Menschengedenken", "von jeher"]),
      hint: "Allgemeinplatz als Einstieg. Mit dem konkreten Befund beginnen.",
    },
    {
      id: "heutige-welt", n: 37, severity: "medium", label: "„In der heutigen …“-Rahmen",
      re: words(["in der heutigen (?:\\p{L}+ )?(?:Welt|Zeit|Gesellschaft|Arbeitswelt|Wirtschaft|Geschäftswelt)", "im (?:digitalen )?Zeitalter de[rs]", "in Zeiten de[rs] (?:\\p{L}+ )?(?:Digitalisierung|Wandels)", "in einer zunehmend (?:\\p{L}+) Welt"]),
      hint: "Generischer Zeitrahmen. Konkret machen (Jahr, Studie, Zahl) oder streichen.",
    },
    {
      id: "ueberbehauptung", n: 41, severity: "medium", label: "Über-Behauptung",
      re: words(["zweifellos", "zweifelsohne", "unbestreitbar", "ohne Frage", "von (?:entscheidender|zentraler|elementarer|essenzieller) Bedeutung", "grundlegend (?:verändert|gewandelt|neu)", "fundamental"]),
      hint: "Stärker als belegt. Anspruch auf das Belegte verengen.",
    },
    {
      id: "hedging", n: 41, severity: "medium", label: "Absicherungs-Stapel",
      re: words(["(?:könnte|könnten|dürfte|dürften|mag|scheint|scheinen) (?:möglicherweise|eventuell|unter Umständen|gegebenenfalls|womöglich|potenziell)", "möglicherweise eventuell", "potenziell möglich"]),
      hint: "Doppelte Absicherung. Eine Abschwächung reicht.",
      replace: (m) => m.split(/\s+/)[0],
    },
    {
      id: "calque", n: 45, severity: "medium", label: "Anglizismus-Struktur",
      re: words(["macht (?:keinen |wenig |viel |durchaus )?Sinn", "machen (?:keinen |wenig |viel |durchaus )?Sinn", "Sinn machen", "einmal mehr", "nicht wirklich", "in (?:19|20)\\d\\d(?=[ ,.;])"]),
      hint: "Lehnübersetzung aus dem Englischen.",
      replace: (m) => {
        if (/^in (19|20)\d\d$/i.test(m)) return "im Jahr " + m.slice(3);
        if (/^einmal mehr$/i.test(m)) return "erneut";
        if (/^nicht wirklich$/i.test(m)) return null;
        return m.replace(/macht/i, "ergibt").replace(/machen/i, "ergeben").replace(/^Sinn machen$/i, "sinnvoll sein");
      },
    },
    {
      id: "aphorismus", n: 56, severity: "medium", label: "Aphorismus-Formel",
      re: words([
        "(?:ist|wird|bleibt) (?:die|das|der) (?:Währung|Sprache|DNA|Rückgrat|Herzstück|Schlüssel|Fundament|Kompass|Motor) (?:des|der|für|jeder|jedes)",
        "als (?:Rückgrat|Herzstück|DNA|Motor|Kompass|Fundament|Nervensystem|Lebensader) (?:des|der|für|jeder|jedes)",
      ]),
      hint: "Griffige Formel statt prüfbarer Aussage. Was genau wird behauptet?",
    },
    {
      id: "abstrakta", n: 58, severity: "medium", label: "Abstrakta-Stapel",
      re: words(["(?:verschiedene|zahlreiche|vielfältige|diverse|unterschiedliche|zentrale|wesentliche|innovative|geeignete)n? (?:Maßnahmen|Aspekte|Faktoren|Lösungen|Herausforderungen|Ansätze|Potenziale|Dimensionen)"]),
      hint: "Oberbegriff statt Sache. Die konkreten Maßnahmen/Faktoren nennen, wenn sie im Text belegt sind – sonst markieren, nicht erfinden.",
    },
    {
      id: "marker", n: 64, severity: "medium", label: "Modewort", cluster: 2,
      re: words([
        "beleucht\\p{L}*", "eintauch\\p{L}*", "unterstreich\\p{L}*", "unterstrich\\p{L}*", "entfessel\\p{L}*", "revolutionier\\p{L}*",
        "spannend\\p{L}*", "nahtlos\\p{L}*", "vielschichtig\\p{L}*", "facettenreich\\p{L}*", "ganzheitlich\\p{L}*", "maßgeschneidert\\p{L}*",
        "essen[zt]iell\\p{L}*", "maßgeblich\\p{L}*", "Zusammenspiel\\p{L}*", "Spannungsfeld\\p{L}*", "Meilenstein\\p{L}*",
        "(?:digitale|regulatorische|mediale|IT-)Landschaft", "Schlüsselrolle", "von großer Bedeutung", "zentrale Säule",
      ]),
      hint: "Modewort, gehäuft im Absatz. Durch das gewöhnliche Wort ersetzen.",
      suggest: {
        beleucht: "untersuchen / beschreiben", unterstreich: "zeigen / belegen", unterstrich: "zeigte / belegte",
        essenziell: "notwendig", essentiell: "notwendig", maßgeblich: "stark / wesentlich", ganzheitlich: "umfassend",
        nahtlos: "lückenlos / ohne Unterbrechung", zusammenspiel: "Wechselwirkung / Abhängigkeit",
        schlüsselrolle: "→ konkrete Funktion nennen", "von großer bedeutung": "wichtig (und warum)",
      },
    },
    {
      id: "kopula", n: 65, severity: "medium", label: "Kopula-Vermeidung",
      re: words([
        "fungiert als", "fungieren als", "dient als", "dienen als", "verfügt über", "verfügen über", "erweist sich als", "erweisen sich als", "präsentiert sich als",
        // mit Wörtern dazwischen (Verbzweitstellung) bzw. Verb am Satzende
        "fungier(?:t|en|te|ten) (?:[\\p{L}\\p{N}-]+ ){1,4}als", "dien(?:t|en|te|ten) (?:[\\p{L}\\p{N}-]+ ){1,4}als (?=\\p{Lu})",
        "verfüg(?:t|en|te|ten) (?:[\\p{L}\\p{N}-]+ ){1,4}über", "über (?:[\\p{L}\\p{N}-]+ ){1,4}verfüg(?:t|en|te|ten)",
        "zeichne[nt] sich (?:[\\p{L}\\p{N}-]+ ){0,4}durch", "stellt (?:[\\p{L}-]+ ){1,6}dar", "stellen (?:[\\p{L}-]+ ){1,6}dar",
      ]),
      hint: "Gespreizter Ersatz für „ist“/„hat“.",
      replace: (m) => {
        const map = {
          "fungiert als": "ist", "fungieren als": "sind", "dient als": "ist", "dienen als": "sind",
          "verfügt über": "hat", "verfügen über": "haben", "erweist sich als": "ist", "erweisen sich als": "sind",
          "präsentiert sich als": "ist",
        };
        return map[m.toLowerCase()] ?? null;
      },
    },
  ];

  // --------------------------------------------------------------- Rhythmus
  const SUBJUNCTIONS = new Set(["weil", "obwohl", "dass", "nachdem", "wenn", "falls", "sofern", "während", "sodass", "damit", "ob", "als", "bevor", "seit", "seitdem", "bis", "indem", "da", "wodurch", "womit", "wobei", "die", "der", "das", "welche", "welcher"]);
  const INITIAL_FUNCTION = new Set([...SUBJUNCTIONS, "dann", "dort", "hier", "heute", "zudem", "außerdem", "dennoch", "trotzdem", "dabei", "danach", "deshalb", "daher", "darum", "inzwischen", "schließlich", "zunächst", "erst", "später", "gleichzeitig", "so", "in", "an", "auf", "bei", "mit", "nach", "von", "vor", "zu", "über", "unter", "durch", "für", "gegen", "ohne", "um", "aus", "trotz", "wegen", "laut", "ab", "im", "am", "zum", "zur", "beim", "vom", "insbesondere", "allerdings", "jedoch", "somit", "damit", "hierzu", "hierbei", "dafür", "dazu", "demnach", "folglich", "anschließend", "abschließend", "zusammenfassend", "insgesamt"]);
  const ABBREV = ["z. B.", "z.B.", "u. a.", "u.a.", "d. h.", "d.h.", "bzw.", "ca.", "Dr.", "Prof.", "Nr.", "S.", "vgl.", "Vgl.", "Abs.", "Art.", "Kap.", "Abb.", "Tab.", "ff.", "f.", "Hrsg.", "Aufl.", "ggf.", "etc.", "usw.", "inkl.", "evtl.", "Mio.", "Mrd.", "Std.", "Ebd.", "ebd.", "o. J.", "u. U.", "i. d. R.", "s.", "sog.", "gem.", "lt."];
  const DOT = "․";

  function splitSentences(text) {
    let t = text;
    for (const a of ABBREV) t = t.split(a).join(a.replace(/\./g, DOT));
    t = t.replace(/(\d)\.(\d)/g, "$1" + DOT + "$2").replace(/\b(\d{1,2})\.\s+(?=(Januar|Februar|März|April|Mai|Juni|Juli|August|September|Oktober|November|Dezember)\b)/g, "$1" + DOT + " ");
    return t
      .split(/(?<=[.!?])\s+(?=[\p{Lu}\d„"(])/u)
      .map((s) => s.split(DOT).join(".").trim())
      .filter(Boolean);
  }

  const tokens = (s) => s.match(/[\p{L}\p{N}]+(?:[-'][\p{L}\p{N}]+)*/gu) || [];
  const mean = (a) => (a.length ? a.reduce((x, y) => x + y, 0) / a.length : 0);
  const stdev = (a) => {
    if (!a.length) return 0;
    const m = mean(a);
    return Math.sqrt(a.reduce((s, v) => s + (v - m) ** 2, 0) / a.length);
  };

  function rhythm(paragraphs) {
    const sentences = paragraphs.flatMap(splitSentences);
    const lens = sentences.map((s) => tokens(s).length).filter((n) => n > 0);
    const starters = sentences.map((s) => (tokens(s)[0] || "").toLowerCase()).filter(Boolean);
    const subjInit = starters.length ? starters.filter((w) => !INITIAL_FUNCTION.has(w)).length / starters.length : 0;
    const cv = mean(lens) ? stdev(lens) / mean(lens) : 0;
    let run = 0, maxRun = 0;
    for (const s of sentences) {
      if (tokens(s).some((w) => SUBJUNCTIONS.has(w.toLowerCase()))) run = 0;
      else maxRun = Math.max(maxRun, ++run);
    }
    const openerCount = {};
    for (const w of starters) openerCount[w] = (openerCount[w] || 0) + 1;
    // Auffällig ist ein Satzanfang erst, wenn er einen spürbaren Anteil ausmacht
    const repeatedOpeners = Object.entries(openerCount)
      .filter(([w, c]) => c >= 3 && c / starters.length >= 0.15 && !["die", "der", "das"].includes(w))
      .map(([w, c]) => ({ word: w, count: c }));
    const parLens = paragraphs.map((p) => splitSentences(p).length).filter((n) => n > 0);

    const notes = [];
    if (lens.length >= 8 && cv < 0.4) notes.push({ n: 55, label: "Gleichförmige Satzlänge", hint: `Satzlängen schwanken kaum (Variationskoeffizient ${cv.toFixed(2).replace(".", ",")}, Ziel ≥ 0,45). Pro längerem Absatz einen kurzen Satz (< 8 Wörter) oder einen langen (> 25) einbauen – nur wo die Aussage es trägt.` });
    if (starters.length >= 8 && subjInit > 0.75) notes.push({ n: 55, label: "Sätze beginnen fast immer mit dem Subjekt", hint: `${Math.round(subjInit * 100)} % der Sätze starten mit dem Subjekt. Vorfeld variieren: Adverbial, Nebensatz oder Objekt nach vorn.` });
    if (maxRun >= 5) notes.push({ n: 51, label: "Lange Kette von Hauptsätzen", hint: `${maxRun} Hauptsätze in Folge ohne Nebensatz. Zwei davon mit „weil/da/sodass/wobei“ verbinden.` });
    for (const r of repeatedOpeners) notes.push({ n: 55, label: `Satzanfang „${r.word}“ ${r.count}×`, hint: "Gleicher Satzanfang wiederholt sich. Anfang variieren." });
    if (parLens.length >= 4 && Math.max(...parLens) - Math.min(...parLens) <= 1) notes.push({ n: 61, label: "Gleich lange Absätze", hint: "Alle Absätze haben fast gleich viele Sätze. Längen bewusst unterschiedlich halten." });

    return {
      sentences: lens.length,
      meanLength: +mean(lens).toFixed(1),
      cv: +cv.toFixed(2),
      subjectInitial: +subjInit.toFixed(2),
      maxMainClauseRun: maxRun,
      lengths: lens,
      notes,
    };
  }

  // --------------------------------------------------------------- Analyse
  function matchCase(src, repl) {
    if (!repl) return repl;
    if (src[0] && src[0] === src[0].toUpperCase() && src[0] !== src[0].toLowerCase()) return repl[0].toUpperCase() + repl.slice(1);
    return repl;
  }

  function suggestionFor(rule, m) {
    if (!rule.suggest) return null;
    const low = m.toLowerCase();
    for (const [k, v] of Object.entries(rule.suggest)) if (low.startsWith(k)) return v;
    return null;
  }

  /**
   * paragraphs: string[]
   * options: { mode: "formal" | "sachlich", rhythm: boolean }
   * Rückgabe: { findings: [...], rhythm: {...}, score }
   */
  function analyze(paragraphs, options = {}) {
    const mode = options.mode || "formal";
    const findings = [];
    paragraphs.forEach((text, pi) => {
      for (const rule of RULES) {
        if (mode === "formal" && rule.formal === false) continue;
        rule.re.lastIndex = 0;
        const hits = [];
        let m;
        while ((m = rule.re.exec(text))) {
          if (m[0] === "" ) { rule.re.lastIndex++; continue; }
          hits.push(m);
        }
        if (hits.length < (rule.cluster || 1)) continue;
        const occ = {};
        for (const h of hits) {
          const matchText = h[0];
          occ[matchText] = (occ[matchText] || 0) + 1;
          let replacement = null;
          if (typeof rule.replace === "string") replacement = rule.replace;
          else if (typeof rule.replace === "function") replacement = rule.replace(...h);
          if (replacement !== null && replacement !== undefined) replacement = matchCase(matchText, replacement);
          // Konnektor: nur ab dem zweiten Treffer im Absatz das Streichen anbieten
          if (rule.id === "konnektor" && occ[matchText] === 1 && hits.indexOf(h) === 0) replacement = null;
          findings.push({
            rule: rule.id,
            pattern: rule.n,
            severity: rule.severity,
            label: rule.label,
            hint: rule.hint,
            suggestion: suggestionFor(rule, matchText),
            paragraph: pi,
            index: h.index,
            match: matchText,
            occurrence: occ[matchText] - 1, // n-ter gleicher Treffer im Absatz
            replacement: replacement ?? null,
            context: text.slice(Math.max(0, h.index - 40), h.index + matchText.length + 40),
          });
        }
      }
    });
    const order = { high: 0, medium: 1, low: 2 };
    findings.sort((a, b) => order[a.severity] - order[b.severity] || a.paragraph - b.paragraph || a.index - b.index);
    const r = options.rhythm === false ? null : rhythm(paragraphs);
    const words = paragraphs.reduce((s, p) => s + tokens(p).length, 0);
    const weight = findings.reduce((s, f) => s + (f.severity === "high" ? 3 : f.severity === "medium" ? 1.5 : 0.5), 0) + (r ? r.notes.length * 2 : 0);
    const per100 = words ? (weight / words) * 100 : 0;
    return { findings, rhythm: r, words, density: +per100.toFixed(2) };
  }

  const api = { analyze, rhythm, splitSentences, RULES };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.StyleCheck = api;
})(typeof self !== "undefined" ? self : this);

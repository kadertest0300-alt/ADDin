// Aufruf: node --test tests/
const test = require("node:test");
const assert = require("node:assert/strict");
const H = require("../src/stylecheck.js");

const rules = (text, opts) => H.analyze([text], opts).findings.map((f) => f.rule);
const first = (text, rule) => H.analyze([text]).findings.find((f) => f.rule === rule);

test("Kopula-Vermeidung wird mit 'ist/hat' ersetzt", () => {
  assert.equal(first("Das System fungiert als Rahmen.", "kopula").replacement, "ist");
  assert.equal(first("Die Firma verfügt über ein Lager.", "kopula").replacement, "hat");
  assert.equal(first("Die Analyse stellt einen wichtigen Schritt dar.", "kopula").replacement, null);
});

test("Verbzweit- und Verbendstellung werden erkannt", () => {
  assert.ok(rules("In der Praxis spielt das Qualitätsmanagement eine zentrale Rolle.").includes("symbolik"));
  assert.ok(rules("Darum fungiert der IT-Dienstleister als Engpass.").includes("kopula"));
  assert.ok(rules("Es ist bekannt, dass die GmbH über kein Ausweichlager verfügt.").includes("kopula"));
  assert.ok(rules("Hier dient das ERP als Rückgrat der Prozesse.").includes("aphorismus"));
  assert.ok(!rules("Die Daten dienen der Analyse als Grundlage.").includes("kopula"), "kleingeschriebenes Folgewort -> kein Treffer");
});

test("Mechanische Übergänge erst bei Häufung", () => {
  assert.ok(!rules("Darüber hinaus gilt die Frist.").includes("konnektor"));
  const r = H.analyze(["Darüber hinaus gilt A. Zudem gilt B. Außerdem gilt C."]).findings.filter((f) => f.rule === "konnektor");
  assert.equal(r.length, 3);
  assert.equal(r[0].replacement, null, "erster Übergang bleibt");
  assert.equal(r[1].replacement, "");
});

test("Deutsche Anführungszeichen werden korrigiert", () => {
  assert.equal(first("Er nannte es „Wirtschaftsschutz”.", "anfuehrung").replacement, "„Wirtschaftsschutz“");
  assert.ok(!rules("Er nannte es „Wirtschaftsschutz“.").includes("anfuehrung"));
});

test("Generator-Platzhalter APPX wird zu Anhang-Verweis", () => {
  const f = first("APPX_A_Anhang A", "st-artefakt");
  assert.equal(f.match, "APPX_A_");
  assert.equal(f.replacement, "");
});

test("Dezimalpunkt nur bei Einheiten, nicht bei Kapitelnummern", () => {
  assert.equal(first("Der Schaden betrug 3.5 Mrd. Euro.", "dezimal").replacement, "3,5");
  assert.ok(!rules("Wie in Kapitel 2.2 gezeigt.").includes("dezimal"));
});

test("Calques: 'macht Sinn' und 'in 2025'", () => {
  assert.equal(first("Das macht Sinn.", "calque").replacement, "ergibt Sinn");
  assert.equal(first("Das war in 2025 so.", "calque").replacement, "im Jahr 2025");
});

test("Groß-/Kleinschreibung bleibt erhalten", () => {
  assert.equal(first("Fungiert als Rahmen.", "kopula").replacement, "Ist");
});

test("Umlaute zählen als Wortzeichen (keine Treffer mitten im Wort)", () => {
  assert.ok(!rules("Die Zudemüberlegung ist neu.").includes("konnektor"));
});

test("Sätze werden trotz Abkürzungen korrekt getrennt", () => {
  const s = H.splitSentences("Vgl. BSI, 2023, S. 47. Das gilt z. B. für P01. Am 12. Mai 2025 fiel es aus.");
  assert.equal(s.length, 3);
});

test("Rhythmus meldet gleichförmige Satzlängen", () => {
  const p = Array.from({ length: 10 }, (_, i) => `Die Firma prüft heute den Prozess Nummer ${i} sehr genau.`).join(" ");
  const r = H.rhythm([p]);
  assert.ok(r.notes.some((n) => n.n === 55));
});

test("Sauberer Fachtext erzeugt keine Treffer", () => {
  const t = "Die maximal tolerierbare Ausfallzeit der Bestellannahme beträgt 24 Stunden. Weil die Wiederherstellung 48 Stunden dauert, wird die Grenze um einen Tag überschritten.";
  assert.deepEqual(rules(t), []);
});

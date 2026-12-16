// Run with: node test/detect.test.js
const assert = require("assert");
const { detectLanguage } = require("../src/commands.js");

const cases = [
  ["sv", "Hej Anna,\n\nTack för mötet igår. Jag skickar över dokumenten imorgon."],
  ["en", "Hi Anna,\n\nThanks for the meeting yesterday. I will send the documents tomorrow."],
  ["sv", "Låter bra, vi ses på fredag!"],
  ["en", "Sounds good, see you on Friday!"],
  // Short reply in English to a Swedish thread -> follows own text
  ["en", "Thanks, that works for me.\n\n________________________________\nFrån: Erik\nSkickat: måndag\n\nHej, kan du komma på mötet imorgon? Det vore bra."],
  // Very short reply ("Ok!") -> falls back to thread language
  ["sv", "Ok!\n\n________________________________\nFrån: Erik\n\nHej, kan du komma på mötet imorgon? Det vore bra om vi hinner gå igenom allt."],
  ["en", "Ok!\n\nOn Mon, 14 Dec 2026, John wrote:\n> Could you please send me the report by tomorrow?"],
  // Our own Swedish signature already in the body must not turn an English email Swedish
  ["en", "Hi, see the attached file.\n\nMed vänliga hälsningar,\nDitt Namn\nDin titel | Ditt företag"],
  ["en", ""], // default
];

let failed = 0;
for (const [expected, text] of cases) {
  const r = detectLanguage(text);
  const ok = r.lang === expected;
  if (!ok) failed++;
  console.log(`${ok ? "PASS" : "FAIL"}  expected ${expected}, got ${r.lang} (sv=${r.sv}, en=${r.en})  ${JSON.stringify(text.slice(0, 45))}`);
}
assert.strictEqual(failed, 0, `${failed} case(s) failed`);
console.log("\nAll passed.");

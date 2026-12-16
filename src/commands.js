/*
 * Language-aware signature for Outlook (new Outlook on Windows + Outlook on the web).
 *
 * When you press Send, this reads the text you wrote (ignoring the quoted
 * conversation below it), decides if it is Swedish or English, and inserts
 * the matching signature.
 *
 * ── EDIT YOUR SIGNATURES HERE ───────────────────────────────────────────────
 */
const SIGNATURES = {
  en: `
<p style="margin:0;font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222">
  Best regards,<br>
  <b>Your Name</b><br>
  Your Title | Your Company<br>
  +46 70 000 00 00 | <a href="https://example.com">example.com</a>
</p>`,
  sv: `
<p style="margin:0;font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#222">
  Med vänliga hälsningar,<br>
  <b>Ditt Namn</b><br>
  Din titel | Ditt företag<br>
  070-000 00 00 | <a href="https://example.com">example.com</a>
</p>`,
};

// Signature used when the language can't be told apart (empty or very short email).
const DEFAULT_LANGUAGE = "en";
// ─────────────────────────────────────────────────────────────────────────────

const SV_WORDS = new Set((
  "och att det som är på för med jag inte har till av om vi du kan så den ett var hej tack " +
  "hälsningar vänliga mvh eller men från här nu vill ska skulle också bara mycket vad när hur " +
  "vår våra min mitt mina din ditt dina dig mig oss ni er era sig efter över kommer gärna bra " +
  "möte mötet imorgon idag vecka veckan hälsar ses återkommer tror behöver måste finns blir " +
  "något några alla redan just sedan innan mellan utan också hälsning snart fråga frågor"
).split(" "));

const EN_WORDS = new Set((
  "the and to of is you that it for with have this are be on not we can will hi hello thanks " +
  "thank regards your from at or but would could should please what when how our my me us " +
  "they was were been meeting tomorrow today week best kind let know any about just also " +
  "there their which these those here need must some all already since before between without " +
  "question questions soon attached find looking forward"
).split(" "));

/** Cut the quoted previous conversation off a reply/forward (plain-text body). */
function stripQuoted(text) {
  const markers = [
    /^_{5,}\s*$/m,                                                      // Outlook reply separator
    /^-{2,}\s*(Original Message|Ursprungligt meddelande|Forwarded message|Vidarebefordrat meddelande)/im,
    /^\s*(From|Från|Sent|Skickat)\s*:/im,
    /^On .{0,200}wrote:\s*$/im,
    /^Den .{0,200}skrev:\s*$/im,
    /^>/m,
  ];
  let cut = text.length;
  for (const re of markers) {
    const m = re.exec(text);
    if (m && m.index < cut) cut = m.index;
  }
  return text.slice(0, cut);
}

function htmlToText(html) {
  return html.replace(/\s*\n\s*/g, " ").replace(/<br\s*\/?>|<\/p>|<\/div>/gi, "\n")
    .replace(/<[^>]+>/g, "").replace(/&nbsp;/g, " ").replace(/&amp;/g, "&")
    .split("\n").map((l) => l.replace(/\s+/g, " ").trim()).filter(Boolean).join("\n");
}

const normalize = (s) => s.replace(/\s+/g, " ").trim().toLowerCase();

const SIGNATURE_LINES = new Set(
  Object.values(SIGNATURES).flatMap((sig) => htmlToText(sig).split("\n").map(normalize))
);

/** Remove lines of our own signatures so a previously inserted one doesn't sway the result. */
function stripOwnSignatures(text) {
  return text.split(/\r?\n/).filter((line) => !SIGNATURE_LINES.has(normalize(line))).join("\n");
}

function score(text) {
  const words = text.toLowerCase().match(/[a-zåäöéü']+/g) || [];
  let sv = 0, en = 0;
  for (const w of words) {
    if (SV_WORDS.has(w)) sv++;
    else if (/[åäö]/.test(w)) sv++;       // any word with å/ä/ö is a strong Swedish hint
    if (EN_WORDS.has(w)) en++;
  }
  return { sv, en };
}

/** Returns { lang: "sv" | "en", sv, en, usedQuote } */
function detectLanguage(fullText) {
  const newText = stripOwnSignatures(stripQuoted(fullText));
  let s = score(newText);
  let usedQuote = false;
  // Too little of your own text (e.g. "Ok!")? Fall back to the language of the thread.
  if (s.sv + s.en < 2) {
    s = score(stripOwnSignatures(fullText));
    usedQuote = true;
  }
  let lang = DEFAULT_LANGUAGE;
  if (s.sv > s.en) lang = "sv";
  else if (s.en > s.sv) lang = "en";
  return { lang, sv: s.sv, en: s.en, usedQuote };
}

/** Reads the draft, picks the language, inserts the signature. Calls done(err, result). */
function applySignature(done) {
  const item = Office.context.mailbox.item;
  item.body.getAsync(Office.CoercionType.Text, (textRes) => {
    if (textRes.status !== Office.AsyncResultStatus.Succeeded) return done(textRes.error);
    const result = detectLanguage(textRes.value || "");
    item.body.getTypeAsync((typeRes) => {
      const isHtml = typeRes.status !== Office.AsyncResultStatus.Succeeded ||
                     typeRes.value === Office.CoercionType.Html;
      const sig = SIGNATURES[result.lang];
      const content = isHtml ? sig : htmlToText(sig).replace(/[ \t]+/g, " ").trim();
      item.body.setSignatureAsync(
        content,
        { coercionType: isHtml ? Office.CoercionType.Html : Office.CoercionType.Text },
        (setRes) => done(setRes.status === Office.AsyncResultStatus.Succeeded ? null : setRes.error, result)
      );
    });
  });
}

/** OnMessageSend event handler. Never blocks sending, even if something fails. */
function onMessageSendHandler(event) {
  try {
    applySignature(() => event.completed({ allowEvent: true }));
  } catch (e) {
    event.completed({ allowEvent: true });
  }
}

if (typeof Office !== "undefined" && Office.actions && Office.actions.associate) {
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
}

if (typeof module !== "undefined") {
  module.exports = { detectLanguage, stripQuoted, SIGNATURES };
}

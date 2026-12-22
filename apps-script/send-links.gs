/**
 * Paint Shop testers: emails the Google Play opt-in link to people you've added in Play Console.
 *
 * Lives in the Google Sheet that the sign-up form fills (Extensions → Apps Script).
 * How it works:
 *   1. Someone signs up on the page; their answers arrive as a new row.
 *   2. You add their Google Play email to your tester list in Play Console,
 *      then tick "Added to Play" on their row.
 *   3. Menu 🎨 Testers → Send links. Everyone ticked who hasn't had the link yet gets
 *      a friendly email, and "Link sent" gets today's date so nobody gets it twice.
 * iPhone sign-ups are skipped (they're waiting to hear about an iPhone version).
 */

// ---- fill these in -----------------------------------------------------------------
// The "Join on the web" link from Play Console → Closed testing → Testers (it starts working
// once Google approves the test).
const OPT_IN_LINK = "PASTE-THE-OPT-IN-LINK-HERE";
const SIGN_OFF = "Zoe";                         // how the email is signed
const FEEDBACK_EMAIL = "zoes21bots@gmail.com";  // shown in the email for questions
// ---------------------------------------------------------------------------------------

const H = {                                     // the form's question titles = column headers
  name: "Name or nickname",
  email: "Google Play email",
  phone: "Phone",
  added: "Added to Play",
  sent: "Link sent",
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu("🎨 Testers")
    .addItem("Send links", "sendLinks")
    .addItem("Set up the columns", "setUpColumns")
    .addToUi();
}

/** The response tab: the one the form writes to (the first tab with a "Google Play email" header). */
function responseSheet_() {
  for (const sh of SpreadsheetApp.getActive().getSheets()) {
    const head = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
    if (head.indexOf(H.email) >= 0) return sh;
  }
  throw new Error('Couldn\'t find the sign-up responses (no column called "' + H.email + '").');
}

/** Adds the "Added to Play" (tick boxes) and "Link sent" columns if they aren't there yet. */
function setUpColumns() {
  const sh = responseSheet_();
  let head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  for (const title of [H.added, H.sent]) {
    if (head.indexOf(title) < 0) {
      const col = sh.getLastColumn() + 1;
      sh.getRange(1, col).setValue(title).setFontWeight("bold");
      head = sh.getRange(1, 1, 1, col).getValues()[0];
    }
  }
  const addedCol = head.indexOf(H.added) + 1;
  sh.getRange(2, addedCol, Math.max(1, sh.getMaxRows() - 1), 1).insertCheckboxes();
  SpreadsheetApp.getActive().toast('Tick "' + H.added + '" after you add someone in Play Console, then use 🎨 Testers → Send links.', "Ready", 8);
}

function sendLinks() {
  const ui = SpreadsheetApp.getUi();
  if (!/^https:\/\//.test(OPT_IN_LINK)) {
    ui.alert("The opt-in link isn't filled in yet.\n\nPaste it into OPT_IN_LINK at the top of the script (Extensions → Apps Script), save, and try again.");
    return;
  }
  const sh = responseSheet_();
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const col = {};
  for (const k in H) col[k] = head.indexOf(H[k]);
  if (col.added < 0 || col.sent < 0) { setUpColumns(); return sendLinks(); }
  if (sh.getLastRow() < 2) { ui.alert("No sign-ups yet."); return; }

  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues();
  const todo = [];
  rows.forEach((r, i) => {
    const email = String(r[col.email]).trim();
    if (r[col.added] === true && !r[col.sent] && email && r[col.phone] !== "iPhone") todo.push({ row: i + 2, email: email, name: String(r[col.name]).trim() });
  });
  if (!todo.length) { ui.alert('Nobody to send to.\n\nTick "' + H.added + '" for people you\'ve added in Play Console first.'); return; }

  const names = todo.map(t => "• " + (t.name || "(no name)") + "  <" + t.email + ">").join("\n");
  if (ui.alert("Send the test link to " + todo.length + (todo.length === 1 ? " person" : " people") + "?\n\n" + names,
               ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;

  let sent = 0;
  const failed = [];
  for (const t of todo) {
    try {
      MailApp.sendEmail({ to: t.email, subject: "Your Paint Shop test link 🎨", body: plain_(t.name), htmlBody: html_(t.name), name: SIGN_OFF + " (Paint Shop)" });
      sh.getRange(t.row, col.sent + 1).setValue(new Date());
      sent++;
    } catch (e) {
      failed.push(t.email + ": " + e.message);
    }
  }
  ui.alert("Sent " + sent + " link" + (sent === 1 ? "" : "s") + "." + (failed.length ? "\n\nCouldn't send:\n" + failed.join("\n") : "") +
           "\n\n(Google lets a personal account send about 100 of these a day.)");
}

function plain_(name) {
  return "Hi " + (name || "there") + "!\n\n" +
    "Thank you so much for testing Paint Shop! You're on the list, so here's your link:\n\n" + OPT_IN_LINK + "\n\n" +
    "1. Open it on your Android phone, signed in with this same Google account.\n" +
    "2. Tap \"Become a tester\", then \"Download it on Google Play\".\n" +
    "3. Play a little, and please stay in the test for 14 days. Google needs that before the game can go public.\n\n" +
    "If the page says you're not invited, you're probably signed in with a different Google account. Questions or bugs? " +
    "Use Send feedback in the game's pause menu, or email " + FEEDBACK_EMAIL + ".\n\n" +
    "Thank you!!\n" + SIGN_OFF + " 💕";
}

function html_(name) {
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  return '<div style="font-family:Segoe UI,Roboto,sans-serif;font-size:16px;color:#5a3a30;max-width:520px">' +
    "<p>Hi " + esc(name || "there") + "!</p>" +
    "<p>Thank you so much for testing <b>Paint Shop</b>! You're on the list, so here's your link:</p>" +
    '<p style="text-align:center;margin:22px 0"><a href="' + esc(OPT_IN_LINK) + '" style="background:#ff8fa3;color:#fff;text-decoration:none;font-weight:bold;padding:12px 22px;border-radius:14px;display:inline-block">Join the Paint Shop test 🎨</a></p>' +
    "<ol><li>Open it on your Android phone, signed in with this same Google account.</li>" +
    "<li>Tap <b>Become a tester</b>, then <b>Download it on Google Play</b>.</li>" +
    "<li>Play a little, and please stay in the test for <b>14 days</b>. Google needs that before the game can go public.</li></ol>" +
    '<p style="color:#a5786a;font-size:14px">If the page says you\'re not invited, you\'re probably signed in with a different Google account. ' +
    "Questions or bugs? Use <b>Send feedback</b> in the game's pause menu, or email " + esc(FEEDBACK_EMAIL) + ".</p>" +
    "<p>Thank you!!<br>" + esc(SIGN_OFF) + " 💕</p></div>";
}

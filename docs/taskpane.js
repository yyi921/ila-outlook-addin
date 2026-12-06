/* iLA task pane (Manual mode).
   Shows the processes that fit the open email, closest first; runs one on request;
   and teaches a new process from a demonstration on the open email.
   The logic lives in engine.js (what a process does) and mail.js (the mailbox). */
(function () {
"use strict";
const CFG = window.ILA_CONFIG || {};
const E = window.ILAEngine;
const GRAPH_SCOPE = "https://graph.microsoft.com/Mail.ReadWrite";
const API_SCOPE = `api://${CFG.clientId}/access_as_user`;
const MAX_TEACH_FILE = 10 * 1024 * 1024;   // larger attachments are named but not opened while teaching
const MAX_TEACH_PDF = 4 * 1024 * 1024;     // scanned PDFs up to this size are shown to the AI as they are
const MAX_REPAIRS = 2;                     // times a failing recipe is sent back for correction

let inOutlook = false;
let mail = null;            // ILAMail (Outlook) or ILAMock (browser)
let pca = null;
let processes = [];
let email = null;           // the open email
let view = "home";          // home | teach | review | busy
let loadSeq = 0;
let itemChangedWhileAway = false;
let teach = null;           // { instruction, files, digest, recipe, preview, error, saveFile: {name: bool} }

if (window.pdfjsLib) window.pdfjsLib.GlobalWorkerOptions.workerSrc = "vendor/pdf.worker.min.js";

Office.onReady(async (info) => {
  inOutlook = info.host === Office.HostType.Outlook;
  try {
    if (!inOutlook) { mail = window.ILAMock.create(); status(""); email = blankEmail(); return renderHome(); }
    if (!CFG.clientId) return status("iLA is not set up yet: add the Entra client ID to config.js (see README).");
    if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1"))
      return status("This Outlook version can't sign iLA in. Use Outlook on the web, new Outlook, or a current classic Outlook.");
    mail = window.ILAMail.create(() => token([GRAPH_SCOPE]));
    try { await token([GRAPH_SCOPE], true); }
    catch { return renderConnect(); }
    await start();
  } catch (e) { status("iLA could not start: " + (e.message || e)); }
});

async function start() {
  status("Opening your iLA folders…");
  await mail.ensureFolders();
  processes = await mail.listProcesses();
  if (Office.context.mailbox.addHandlerAsync)
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, onItemChanged);
  await loadItem();
}

/* ---------- Sign-in ---------- */

async function token(scopes, silentOnly) {
  if (!pca) {
    pca = await msal.createNestablePublicClientApplication({
      auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/common" },
    });
  }
  try { return (await pca.acquireTokenSilent({ scopes })).accessToken; }
  catch (e) {
    if (silentOnly) throw e;
    return (await pca.acquireTokenPopup({ scopes })).accessToken;
  }
}

function renderConnect() {
  status("");
  const box = clear();
  box.append(
    el("p", "", "iLA works inside an iLA folder in your mailbox. It reads the email you open, saves draft replies and files the email. It never sends email."),
    button("Connect iLA to my mailbox", "primary", async (b) => {
      b.disabled = true;
      try { await token([GRAPH_SCOPE]); await start(); }
      catch (e) { b.disabled = false; status("Could not connect: " + (e.message || e)); }
    }),
  );
}

/* ---------- The open email ---------- */

function onItemChanged() {
  if (view === "home") { banner(""); loadItem(); }
  else itemChangedWhileAway = true;      // don't pull the email out from under Teach or Run
}

async function loadItem() {
  const seq = ++loadSeq;
  const item = Office.context.mailbox.item;
  if (!item || !item.itemId) { email = null; status(""); return renderHome(); }
  status("Reading email…");
  try {
    const id = Office.context.mailbox.convertToRestId(item.itemId, Office.MailboxEnums.RestVersion.v2_0);
    const loaded = await mail.getEmail(id);
    if (seq !== loadSeq) return;         // the user has moved on to another email
    email = loaded; status(""); renderHome();
  } catch (e) {
    if (seq !== loadSeq) return;
    email = null; renderHome(); status("Could not read this email: " + (e.message || e));
  }
}

function blankEmail() {
  return { id: "browser", subject: "", from: { name: "", address: "" }, received: new Date().toISOString(), bodyText: "", attachments: [], processed: null };
}

async function goHome(message) {
  view = "home"; teach = null;
  banner(message || "");
  if (inOutlook && itemChangedWhileAway) { itemChangedWhileAway = false; return loadItem(); }
  renderHome();
}

/* ---------- Home: matching processes ---------- */

function renderHome() {
  view = "home";
  const box = clear();
  if (!inOutlook) box.append(browserEmailForm());
  if (!email) { box.append(el("p", "muted", "Select an email to see the processes that fit it.")); return; }

  if (inOutlook) {
    const meta = el("dl");
    [["From", email.from.name ? `${email.from.name} <${email.from.address}>` : email.from.address || "—"],
     ["Subject", email.subject || "(no subject)"],
     ["Files", email.attachments.map((a) => a.name).join(", ") || "none"]].forEach(([k, v]) => meta.append(el("dt", "", k), el("dd", "", v)));
    box.append(meta);
  }
  if (email.processed) {
    box.append(el("p", "note warn", `iLA already processed this email with "${email.processed.name}" on ${new Date(email.processed.at).toLocaleDateString("en-AU")}.`));
  }

  const ranked = E.rank(processes, email);
  const matches = ranked.filter((r) => r.match.isMatch), others = ranked.filter((r) => !r.match.isMatch);

  box.append(el("h2", "", matches.length ? "Matching processes" : "No matching process"));
  if (!matches.length) box.append(el("p", "muted", processes.length ? "None of your processes fits this email closely." : "You have not taught iLA a process yet. Open an email of the kind you want handled and teach iLA what to do with it."));
  matches.forEach((r) => box.append(processCard(r, true)));

  box.append(el("div", "actions", null, [button("Teach iLA a new process", matches.length ? "" : "primary", () => renderTeach())]));

  if (others.length) {
    box.append(el("h2", "", "Other processes"));
    others.forEach((r) => box.append(processCard(r, false)));
  }
}

function processCard(r, isMatch) {
  const p = r.process, m = r.match;
  const card = el("div", "card" + (isMatch ? "" : " dim"));
  card.append(el("div", "card-head", null, [el("strong", "", p.recipe.name), el("span", "pct", Math.round(m.score * 100) + "% match")]));
  if (p.recipe.description) card.append(el("p", "small muted", p.recipe.description));
  const chips = el("div", "chips");
  m.parts.forEach((part) => {
    const cls = part.score === 1 ? "yes" : part.score === 0 ? "no" : "part";
    const chip = el("span", "chip " + cls, (part.score === 1 ? "✓ " : part.score === 0 ? "✗ " : "~ ") + part.label);
    chip.title = (part.hit.length ? "Found: " + part.hit.join(", ") : "") + (part.hit.length && part.missed.length ? "\n" : "") + (part.missed.length ? "Not found: " + part.missed.join(", ") : "");
    chips.append(chip);
  });
  card.append(chips);

  const note = el("p", "note");
  const run = button(email.processed ? "Run again" : "Run", isMatch ? "primary" : "", () => runProcess(p, note, run));
  if (!m.runnable) { run.disabled = true; note.textContent = "This email is missing: " + m.missing.join(", "); note.className = "note warn"; }
  const row = el("div", "actions tight", null, [run]);
  const del = button("Delete", "link", () => {
    row.replaceChildren(
      el("span", "small", "Delete this process?"),
      button("Yes, delete", "link danger", async () => {
        try { await mail.deleteProcess(p.id); processes = processes.filter((x) => x.id !== p.id); renderHome(); }
        catch (e) { note.textContent = "Could not delete: " + e.message; note.className = "note bad"; }
      }),
      button("Keep", "link", () => renderHome()),
    );
  });
  row.append(del);
  card.append(row, note);
  return card;
}

/* ---------- Run ---------- */

async function runProcess(p, note, btn) {
  if (view !== "home") return;
  view = "busy"; btn.disabled = true; banner("");
  const say = (t, cls) => { note.textContent = t; note.className = "note " + (cls || ""); };
  let stage = "build";
  try {
    say("Building the file…");
    const result = await E.run(p.recipe, email, { controlFiles: p.controlFiles });
    stage = "draft";
    say("Saving the draft reply…");
    await mail.createDraftReply(email.id, result.replyBody, result.outputs, result.replyTo);
    stage = "file";
    say("Filing the email…");
    await mail.fileEmail(email.id, { processId: p.recipe.id, name: p.recipe.name, at: new Date().toISOString(), mode: "manual" });
    renderResult(p, result);
  } catch (e) {
    view = "home"; btn.disabled = false;
    const where = stage === "build" ? "Nothing was saved or moved. " : stage === "draft" ? "The email was not moved. " : "The draft reply is in iLA > Draft, but the email could not be moved to iLA > Filed. ";
    say(where + (e.message || e), "bad");
  }
}

function renderResult(p, result) {
  view = "busy";
  const box = clear();
  const names = result.outputs.map((o) => o.filename).join(", ");
  const draft = result.replyTo.length ? `draft to ${result.replyTo.join(", ")}` : "draft reply";
  box.append(el("p", "note good", `Done. A ${draft} with ${names} is in iLA > Draft (not sent), and the email is in iLA > Filed.`));
  result.warnings.forEach((w) => box.append(el("p", "note warn", w)));
  result.outputs.forEach((o) => box.append(outputPreview(o)));
  box.append(el("div", "actions", null, [button("Back", "primary", () => { itemChangedWhileAway = true; goHome(); })]));
}

function outputPreview(o) {
  const wrap = el("div", "output");
  const head = el("div", "card-head", null, [el("strong", "", o.filename), el("span", "muted small", o.headers.length ? `${o.rows.length} line${o.rows.length === 1 ? "" : "s"}` : "")]);
  wrap.append(head);
  if (o.title) wrap.append(el("p", "small", o.title));
  const pairs = (o.details || []).concat(o.footer || []);
  if (pairs.length) {
    const dl = el("dl", "pairs");
    pairs.forEach((d) => dl.append(el("dt", "", d.label), el("dd", "", d.value)));
    wrap.append(dl);
  }
  if (o.headers.length) {
    const scroller = el("div", "table-scroll");
    const table = el("table");
    table.append(el("tr", "", null, o.headers.map((h) => el("th", "", h))));
    o.rows.slice(0, 8).forEach((r) => table.append(el("tr", "", null, r.map((c) => el("td", "", c)))));
    scroller.append(table);
    wrap.append(scroller);
  }
  if ((o.appended || []).length) wrap.append(el("p", "small muted", "Followed by: " + o.appended.join(", ")));
  if (o.rows.length > 8) wrap.append(el("p", "small muted", `First 8 of ${o.rows.length} lines shown.`));
  wrap.append(button("Download " + o.filename, "link", () => download(o.filename, o.bytes, o.mime)));
  return wrap;
}

/* ---------- Teach ---------- */

function renderTeach() {
  if (!email) return;
  view = "teach"; banner("");
  teach = { instruction: "", files: [], saveFile: {}, recipe: null, preview: null, error: "", editId: null };
  const box = clear();
  box.append(el("h2", "", "Teach iLA"));
  box.append(el("p", "muted", `Using this email as the example${email.subject ? ` ("${email.subject}")` : ""}. Tell iLA what you do with emails like it.`));
  const ta = el("textarea"); ta.rows = 4; ta.placeholder = "For example: Create a journal from this stock transfer using this template";
  const files = el("input"); files.type = "file"; files.multiple = true;
  const note = el("p", "note");
  box.append(ta, el("label", "field", "Template or reference file (optional)", [files]), note);
  if (!CFG.apiBase) note.textContent = inOutlook ? "Teaching is not set up yet: add apiBase to config.js (see README)." : "No teaching service is set (apiBase in config.js). Paste a recipe below to try the rest of the flow.";
  note.className = "note warn";
  let paste = null;
  if (!CFG.apiBase && !inOutlook) { paste = el("textarea"); paste.rows = 5; paste.placeholder = "Recipe JSON (browser testing only)"; box.append(paste); }

  const go = button("Continue", "primary", async () => {
    teach.instruction = ta.value.trim();
    if (!teach.instruction && !paste) { note.textContent = "Tell iLA what to do with this email."; note.className = "note bad"; return; }
    go.disabled = true;
    try {
      teach.files = await Promise.all([...files.files].map(async (f) => ({ name: f.name, bytes: new Uint8Array(await f.arrayBuffer()) })));
      if (paste) { teach.recipe = finishRecipe(JSON.parse(paste.value)); await tryRecipe(); return renderReview(); }
      await teachRound({}, (t) => { note.textContent = t; note.className = "note"; });
      renderReview();
    } catch (e) { go.disabled = false; note.textContent = e.message || String(e); note.className = "note bad"; }
  });
  go.disabled = !CFG.apiBase && inOutlook;
  box.append(el("div", "actions", null, [go, button("Cancel", "", () => goHome())]));
}

/* The cut-down view of the email and files that the teaching service sees. */
async function buildDigest() {
  const pdfs = [], attachments = [], controlFiles = [];
  const look = async (name, size, getBytes, into) => {
    if (size > MAX_TEACH_FILE) { into.push({ name, size, note: "too large to open while teaching" }); return; }
    const bytes = await getBytes();
    const d = await E.digestFile(name, bytes);
    if (d.ext === "pdf" && d.hasText === false && bytes.length <= MAX_TEACH_PDF && pdfs.length < 3) {
      pdfs.push({ name, data: window.ILAMail.bytesToB64(bytes) });
      d.note = "no readable text (a scan); the file itself is attached for you to look at";
    }
    into.push(d);
  };
  for (const a of email.attachments) await look(a.name, a.size || 0, a.getBytes, attachments);
  for (const f of teach.files) await look(f.name, f.bytes.length, async () => f.bytes, controlFiles);
  return {
    email: { from: email.from, subject: email.subject, received: email.received, body: email.bodyText.slice(0, 6000) },
    attachments, controlFiles, pdfs,
  };
}

async function callTeach(extra) {
  const headers = { "Content-Type": "application/json" };
  if (inOutlook) headers.Authorization = "Bearer " + (await token([API_SCOPE]));
  const res = await fetch(CFG.apiBase.replace(/\/$/, "") + "/teach", {
    method: "POST", headers, body: JSON.stringify(Object.assign({ instruction: teach.instruction }, teach.digest, extra)),
  });
  let data = null;
  try { data = await res.json(); } catch { /* not JSON */ }
  if (!res.ok || !data || !data.recipe) throw new Error((data && data.error) || `The teaching service returned ${res.status}.`);
  return data.recipe;
}

/* Fields iLA sets itself, whatever the teaching service returned. */
function finishRecipe(r) {
  const prev = teach.recipe || {};
  return Object.assign({}, r, { schema: E.SCHEMA, id: prev.id || newId(), mode: "manual", createdAt: prev.createdAt || new Date().toISOString() });
}

/* Runs the recipe on the example email. The result is the preview the user approves. */
async function tryRecipe() {
  teach.preview = null; teach.error = "";
  const errs = E.validate(teach.recipe);
  if (errs.length) { teach.error = errs.join(" "); return; }
  try { teach.preview = await E.run(teach.recipe, email, { controlFiles: teach.files }); }
  catch (e) { teach.error = e.message || String(e); }
}

/* One request to the teaching service, then up to MAX_REPAIRS corrections if the result doesn't run. */
async function teachRound(extra, say) {
  say("Reading the email and files…");
  if (!teach.digest) teach.digest = await buildDigest();
  say("iLA is working out the steps. This can take a minute…");
  teach.recipe = finishRecipe(await callTeach(extra));
  await tryRecipe();
  for (let i = 0; teach.error && i < MAX_REPAIRS; i++) {
    say("Checking the result against this email…");
    teach.recipe = finishRecipe(await callTeach({ previous: stripMeta(teach.recipe), error: teach.error }));
    await tryRecipe();
  }
}
function stripMeta(r) { const c = Object.assign({}, r); ["schema", "id", "mode", "createdAt"].forEach((k) => delete c[k]); return c; }

/* ---------- Review and approve ---------- */

function renderReview() {
  view = "review";
  const r = teach.recipe, box = clear();
  const d = E.describe(r);
  box.append(el("h2", "", "Review the process"));

  const name = el("input"); name.value = r.name || "";
  box.append(el("label", "field", "Name", [name]));

  box.append(el("h3", "", "iLA will offer it on emails where"));
  const c = r.criteria;
  const senders = csvInput(c.senders), subject = csvInput(c.subjectKeywords), body = csvInput(c.bodyKeywords);
  box.append(el("label", "field", "Sender is (address or domain)", [senders]),
             el("label", "field", "Subject contains", [subject]),
             el("label", "field", "Body contains", [body]));
  const attRules = d.criteria.filter((x) => x.startsWith("Has "));
  if (attRules.length) box.append(el("ul", "plain", null, attRules.map((x) => el("li", "", x))));
  box.append(el("p", "small muted", "Separate several with commas. The more of these an email meets, the higher the process is listed."));

  box.append(el("h3", "", "Steps"));
  box.append(el("ol", "", null, d.steps.map((s) => el("li", "", s))));
  if (r.notes) box.append(el("p", "note warn", r.notes));

  box.append(el("h3", "", "Result on this email"));
  if (teach.preview) {
    teach.preview.warnings.forEach((w) => box.append(el("p", "note warn", w)));
    teach.preview.outputs.forEach((o) => box.append(outputPreview(o)));
    if (teach.preview.replyTo.length) box.append(el("p", "small muted", "Draft addressed to: " + teach.preview.replyTo.join(", ")));
    if (teach.preview.replyBody) box.append(el("p", "small muted", "Draft text: " + teach.preview.replyBody));
  } else {
    box.append(el("p", "note bad", "iLA could not produce the file from this email: " + teach.error));
  }

  teach.files.forEach((f) => {
    if (!(f.name in teach.saveFile)) teach.saveFile[f.name] = null;
    const line = el("div", "offer");
    const paint = () => {
      const v = teach.saveFile[f.name];
      line.replaceChildren(
        el("span", "", v === null ? `Save ${f.name} as a control file with this process?` : v ? `${f.name} will be saved with this process.` : `${f.name} will not be saved.`),
        button("Yes", "link" + (v === true ? " on" : ""), () => { teach.saveFile[f.name] = true; paint(); }),
        button("No", "link" + (v === false ? " on" : ""), () => { teach.saveFile[f.name] = false; paint(); }),
      );
    };
    paint(); box.append(line);
  });

  const answers = [];
  const questions = (r.questions || []).filter(Boolean);
  if (questions.length) box.append(el("h3", "", "Questions from iLA"));
  questions.forEach((q) => { const i = el("input"); answers.push({ question: q, input: i }); box.append(el("label", "field", q, [i])); });
  const change = el("textarea"); change.rows = 2; change.placeholder = "Anything to change? For example: put the amount in the Credit column";
  const note = el("p", "note");
  box.append(change, note);

  const readCriteria = () => { r.name = name.value.trim(); c.senders = csvRead(senders); c.subjectKeywords = csvRead(subject); c.bodyKeywords = csvRead(body); };
  const update = button("Update", "", async () => {
    const given = answers.filter((a) => a.input.value.trim()).map((a) => ({ question: a.question, answer: a.input.value.trim() }));
    if (!given.length && !change.value.trim()) { note.textContent = "Answer a question or describe a change first."; note.className = "note warn"; return; }
    readCriteria(); update.disabled = approve.disabled = true;
    try {
      await teachRound({ previous: stripMeta(r), answers: given, change: change.value.trim() }, (t) => { note.textContent = t; note.className = "note"; });
      renderReview();
    } catch (e) { update.disabled = false; approve.disabled = !teach.preview; note.textContent = e.message || String(e); note.className = "note bad"; }
  });
  update.disabled = !CFG.apiBase;
  const approve = button("Approve", "primary", async () => {
    readCriteria();
    const errs = E.validate(r);
    if (errs.length) { note.textContent = errs[0]; note.className = "note bad"; return; }
    const keep = teach.files.filter((f) => teach.saveFile[f.name] === true);
    const needed = (r.inputs || []).filter((i) => i.source === "control").map((i) => i.nameContains)
      .concat((r.outputs || []).filter((o) => o.format === "pdf" && o.template).map((o) => o.template));
    const lost = needed.filter((n) => !keep.some((f) => f.name.toLowerCase().includes(String(n).toLowerCase())));
    if (lost.length) { note.textContent = `This process reads ${lost.join(", ")} each time it runs, so that file has to be saved with it. Choose Yes above.`; note.className = "note bad"; return; }
    approve.disabled = update.disabled = true;
    try {
      const saved = await mail.saveProcess(Object.assign({}, r, { questions: [] }), keep, teach.editId);
      processes = processes.filter((x) => x.id !== teach.editId).concat([saved]);
      goHome(`"${r.name}" is saved. iLA will offer it on emails that fit.`);
    } catch (e) { approve.disabled = false; update.disabled = !CFG.apiBase; note.textContent = "Could not save: " + (e.message || e); note.className = "note bad"; }
  });
  approve.disabled = !teach.preview;
  box.append(el("div", "actions", null, [approve, update, button("Cancel", "", () => goHome())]));
}

/* ---------- Browser testing (not Outlook) ---------- */

function browserEmailForm() {
  const wrap = el("div", "card");
  wrap.append(el("p", "small muted", "Browser test mode: there is no mailbox here. Describe an email and pick its attachments. Nothing is sent or saved."));
  const from = el("input"); from.value = email.from.address; from.placeholder = "sender@example.com";
  const subject = el("input"); subject.value = email.subject;
  const body = el("textarea"); body.rows = 2; body.value = email.bodyText;
  const files = el("input"); files.type = "file"; files.multiple = true;
  wrap.append(el("label", "field", "From", [from]), el("label", "field", "Subject", [subject]), el("label", "field", "Body", [body]),
              el("label", "field", `Attachments${email.attachments.length ? " (" + email.attachments.map((a) => a.name).join(", ") + ")" : ""}`, [files]));
  wrap.append(button("Use this email", "", async () => {
    const picked = await Promise.all([...files.files].map(async (f) => {
      const bytes = new Uint8Array(await f.arrayBuffer());
      return { name: f.name, size: bytes.length, getBytes: async () => bytes };
    }));
    email = Object.assign(blankEmail(), { from: { name: "", address: from.value.trim() }, subject: subject.value.trim(), bodyText: body.value.trim(),
      attachments: picked.length ? picked : email.attachments });
    renderHome();
  }));
  return wrap;
}

/* ---------- Small helpers ---------- */

function csvInput(values) { const i = el("input"); i.value = (values || []).join(", "); return i; }
function csvRead(input) { return input.value.split(",").map((s) => s.trim()).filter(Boolean); }
function newId() { return (crypto.randomUUID && crypto.randomUUID()) || "p" + Date.now() + Math.random().toString(16).slice(2); }

function download(filename, bytes, mime) {
  const a = el("a");
  a.href = URL.createObjectURL(new Blob([bytes], { type: mime }));
  a.download = filename;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
function el(tag, cls, txt, kids) {
  const e = document.createElement(tag);
  if (cls) e.className = cls;
  if (txt != null) e.textContent = txt;
  if (kids) e.append(...kids);
  return e;
}
function button(label, cls, onClick) {
  const b = el("button", cls, label);
  b.type = "button";
  b.addEventListener("click", () => onClick(b));
  return b;
}
function clear() { const v = document.getElementById("view"); v.replaceChildren(); return v; }
function status(msg) { const s = document.getElementById("status"); s.textContent = msg; s.hidden = !msg; }
function banner(msg) { const b = document.getElementById("banner"); b.textContent = msg; b.hidden = !msg; }
})();

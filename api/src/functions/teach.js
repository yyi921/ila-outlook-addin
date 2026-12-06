/* POST /api/teach
   The pane sends a demonstration (the user's instruction, a cut-down view of the email
   and its files). Claude returns a process in iLA's recipe format. Nothing is stored and
   no email content is logged. The pane checks the recipe by running it; if that fails it
   calls again with the error so the recipe can be corrected. */
const { app } = require("@azure/functions");
const Anthropic = require("@anthropic-ai/sdk");
const { zodOutputFormat } = require("@anthropic-ai/sdk/helpers/zod");
const { z } = require("zod");

const MODEL = process.env.ILA_MODEL || "claude-opus-5-5";
const EFFORT = process.env.ILA_EFFORT || "medium";
const CLIENT_ID = process.env.ILA_CLIENT_ID || "";
const MAX_BODY = 12 * 1024 * 1024;

const Recipe = z.object({
  name: z.string(),
  description: z.string(),
  criteria: z.object({
    senders: z.array(z.string()),
    subjectKeywords: z.array(z.string()),
    bodyKeywords: z.array(z.string()),
    attachments: z.array(z.object({ ext: z.string(), nameKeywords: z.array(z.string()) })),
  }),
  inputs: z.array(z.object({
    name: z.string(),
    kind: z.enum(["table", "text", "lines", "files"]),
    source: z.enum(["attachment", "control", "body"]),
    ext: z.string(),
    nameContains: z.string(),
    sheet: z.string(),
    headerRow: z.number().int(),
    pattern: z.string(),
  })),
  fields: z.array(z.object({
    name: z.string(),
    from: z.enum(["subject", "body", "sender", "senderName", "received", "attachmentName", "text", "cell", "formula"]),
    input: z.string(),
    pattern: z.string(),
    type: z.enum(["text", "number", "date"]),
    optional: z.boolean(),
  })),
  outputs: z.array(z.object({
    filename: z.string(),
    format: z.enum(["csv", "xlsx", "xls", "pdf"]),
    includeHeader: z.boolean(),
    headers: z.array(z.string()),
    lines: z.array(z.object({ rowsFrom: z.string(), where: z.string(), values: z.array(z.string()) })),
    title: z.string(),
    details: z.array(z.object({ label: z.string(), value: z.string() })),
    footer: z.array(z.object({ label: z.string(), value: z.string() })),
    template: z.string(),
    splitBy: z.string(),
    append: z.string(),
  })),
  reply: z.object({ to: z.string(), body: z.string() }),
  questions: z.array(z.string()),
  notes: z.string(),
});

const SYSTEM = `You set up automations for iLA, an Outlook add-in used by accountants and bookkeepers. A user has opened one email and is showing iLA a task they do whenever an email like it arrives: typically, read the attachment and produce a file such as a journal in CSV or Excel. The file can also be a PDF, such as an invoice. From this one demonstration you write a "recipe": a JSON description of how to recognise such emails and what to build from them.

The recipe is not run by you. It is run later by a small deterministic engine inside the add-in, on future emails you will never see, with no AI involved. So the recipe has to capture the general rule behind the demonstration, using only what the engine can do, described below. You see a cut-down view of the email and files (first rows of each sheet, the first part of any text), which is enough to learn the layout; the engine reads the whole file.

After you answer, the add-in immediately runs your recipe on the demonstration email and shows the user the resulting file. If the run fails you are sent the error together with your previous recipe, and should return a corrected one.

## Recipe parts

criteria: how to recognise the email. Each rule that is present is scored and the user sees the closest matching processes first, so pick rules that will hold for the next email of this kind and leave out anything specific to this one (dates, reference numbers, a person's first name in the greeting).
- senders: full addresses, or a domain such as "supplier.com" when anyone at that organisation may send it. Leave empty if the sender is the user themselves or clearly incidental.
- subjectKeywords: short stable phrases from the subject, lower case.
- bodyKeywords: only when the body carries a reliable phrase; otherwise empty.
- attachments: one entry per file the task needs. ext without the dot ("xlsx", "pdf"); nameKeywords are stable parts of the file name, or empty.

inputs: what the engine reads. name is one word and is how formulas refer to it.
- kind "table", source "attachment" or "control": a spreadsheet or CSV read as rows keyed by the header row. sheet is the sheet name ("" = first sheet). headerRow is the 1-based row holding the column headings (0 = the first row with two or more values). ext and nameContains choose the attachment; for a control file, nameContains is its exact file name.
- kind "text": the whole text of a PDF or text attachment, or of the email body (source "body"), for fields to search.
- kind "lines": text split into lines, keeping the lines that match pattern, a regular expression with named groups such as "(?<Invoice>INV-\\d+)\\s+(?<Amount>[\\d,.]+)". Each matching line becomes a row whose columns are the group names. Use this for line items in a PDF. PDF text arrives one visual line per line, with wider gaps as three spaces.
- kind "files": one row per attachment that fits ext/nameContains, with columns Name, Extension and Size. Use it when each attachment is one record and the values are in the file names.
Set fields that do not apply to "" or 0.

fields: single named values. from says where to look: "subject", "body", "sender", "senderName", "received" (date of the email), "attachmentName" (file name of the input named in input), "text" (text of that input), "cell" (pattern is a cell reference such as "B3" on a table input) or "formula" (pattern is a formula over earlier fields). For the searching kinds, pattern is a regular expression and the value is its first capture group; matching ignores case. type "number" strips currency symbols and commas; type "date" accepts most written dates, day before month, and stores YYYY-MM-DD. optional false means the run stops with a clear message when the value is missing, which is usually what the user wants.

outputs: the files to build. headers are the column headings; when the user supplies a template file, copy its headings exactly and in order. lines describe the rows: each line has rowsFrom (an input name: one output row per row of that input; "" for a single fixed row), where (a formula; the row is kept when it is true; "" keeps all) and values (one formula per column, "" for an empty cell). Several lines are written one after another, so a journal with a debit and a credit per source row is two lines with the same rowsFrom. format is "csv", "xlsx", "xls" or "pdf". filename, title, reply.to and reply.body are plain text that may contain formulas in braces, e.g. "journal {date(received, \\"YYMMDD\\")}.csv".

PDF outputs (format "pdf") use four more parts; for other formats set them to "" or []:
- title: the heading at the top of the page, e.g. "Tax invoice {invoiceNo}".
- details: label and value pairs printed under the title (invoice number, date, bill-to and so on). Each value is a formula.
- headers and lines: the table of line items, exactly as for a spreadsheet. Both may be empty when the document has no table.
- footer: label and value pairs printed after the table, right-aligned, for totals.
The engine lays this out itself as a plain, clean A4 page: it cannot reproduce logos, colours or the exact layout of a sample document. The one way to match a layout exactly is a fillable PDF form: when an uploaded PDF lists formFields, set template to that file's name and give one details (or footer) entry per field you fill, with label equal to the field name; the table is not used in that case, and the file must be saved as a control file. A PDF without formFields cannot be used as a template, so lay the page out with title, details, table and footer instead and say so briefly in notes.
- append: the name of an attachment input whose PDF files are added as extra pages after the built page (for example the original scan behind a cover invoice); "" for none.

splitBy (any format): the name of an input; one file is built per row of that input instead of one file in all. Use it with a "files" input when each attachment needs its own output. filename, title, details and footer may then use that row's columns, e.g. [Name], and so may lines whose rowsFrom is "" or the same input. With append set to the same "files" input, each PDF gets only its own attachment added. Give each file a distinct filename.

reply.body: a short covering note for the draft the files are attached to.
reply.to: who the draft is addressed to. Leave "" to reply to the sender, which is the usual case. When the output should go to someone else, give their address, or a formula in braces that yields it, e.g. "{buyerEmail}" from a field, or a fixed address the user stated; separate several with semicolons. The draft is never sent automatically; the user reviews and sends it.

## Formulas

Values, where and field formulas use this small language, and nothing outside it:
- [Column Name] is a column of the current row; a bare word is a field name, or one of the built-ins subject, sender, senderName, received, today.
- Text in double quotes, numbers, + - * /, & to join text, = <> < > <= >=, parentheses.
- Functions: num(x), text(x), round(x, places), fixed(x, places) (text with exactly that many decimals), abs(x), upper(x), lower(x), trim(x), left(x, n), right(x, n), mid(x, start, n), len(x), replace(x, find, with), contains(x, part), match(x, "regex") (first capture group, or ""), blank(x), not(x), and(...), or(...), if(test, then, else), date(x, "DD/MM/YYYY") (tokens YYYY YY MMM MM M DD D; add a third argument "MDY" when the source is month-first), rownum(), sum("input", "Column"), count("input"), lookup("input", "KeyColumn", key, "ReturnColumn", fallback).
A literal value needs quotes ("JNL"), otherwise it is read as a field name. Inside a formula's quoted regex, write backslashes singly, as in match([Name], "DDTA (\\d+)").

## Control files

Files the user uploads while teaching (a template, an account mapping) can be saved with the process. Read one as an input with source "control" only when the recipe needs its rows at run time, for example a mapping table used with lookup. A spreadsheet template that only fixes the layout needs no input: copy its headings into headers. A fillable PDF form used as an output template is named in that output's template and needs no input either.

## What to return

Fill every part of the recipe. Use the user's own wording for the name where they gave one; otherwise a short name for the task. description is one sentence on what the process does.

questions: ask only what you could not settle from the demonstration and that changes the output, such as which account a line posts to, the sign convention, or which of two plausible columns to use. Make the best assumption in the recipe meanwhile, so the preview is useful. Return an empty list when nothing is open; when the user's answers are included, apply them and do not ask again.

notes: one or two plain sentences for the user when part of the task cannot be done by the engine, saying what and why. The usual case is a scanned PDF with no readable text: the engine can use its file name but not its contents. Otherwise "".`;

/* ----- Who is calling ----- */

let jwks = null;
async function verifyCaller(request) {
  if (process.env.ILA_ALLOW_ANONYMOUS === "1") return "local";
  const auth = request.headers.get("authorization") || "";
  if (!auth.startsWith("Bearer ") || !CLIENT_ID) throw Object.assign(new Error("Sign-in required."), { status: 401 });
  const { createRemoteJWKSet, jwtVerify } = await import("jose");
  jwks = jwks || createRemoteJWKSet(new URL("https://login.microsoftonline.com/common/discovery/v2.0/keys"));
  try {
    const { payload } = await jwtVerify(auth.slice(7), jwks, { audience: [CLIENT_ID, "api://" + CLIENT_ID] });
    const issuerOk = /^https:\/\/login\.microsoftonline\.com\/[0-9a-f-]{36}\/v2\.0$/.test(payload.iss || "") ||
                     /^https:\/\/sts\.windows\.net\/[0-9a-f-]{36}\/$/.test(payload.iss || "");
    if (!issuerOk || !String(payload.scp || "").split(" ").includes("access_as_user")) throw new Error("wrong issuer or scope");
    return payload.oid || payload.sub || "user";
  } catch (e) {
    throw Object.assign(new Error("Sign-in could not be checked: " + e.message), { status: 401 });
  }
}

/* ----- Building the request ----- */

function userContent(d) {
  const blocks = [];
  // Scanned PDFs have no text to describe, so the file itself is shown.
  for (const p of d.pdfs || []) {
    blocks.push({ type: "document", title: p.name, source: { type: "base64", media_type: "application/pdf", data: p.data } });
  }
  const parts = [
    "The user's instruction:\n" + d.instruction,
    "The email being demonstrated on:\n" + JSON.stringify(d.email, null, 1),
    "Its attachments (cut-down view):\n" + JSON.stringify(d.attachments || [], null, 1),
  ];
  if ((d.controlFiles || []).length) parts.push("Files the user uploaded while teaching (possible control files):\n" + JSON.stringify(d.controlFiles, null, 1));
  if (d.previous) parts.push("Your previous recipe:\n" + JSON.stringify(d.previous, null, 1));
  if (d.error) parts.push("Running that recipe on the demonstration email failed with:\n" + d.error + "\nReturn a corrected recipe.");
  if ((d.answers || []).length) parts.push("The user's answers to your questions:\n" + d.answers.map((a) => `Q: ${a.question}\nA: ${a.answer}`).join("\n\n"));
  if (d.change) parts.push("The user asks for this change to the recipe:\n" + d.change);
  blocks.push({ type: "text", text: parts.join("\n\n---\n\n") });
  return blocks;
}

function checkRequest(d) {
  if (!d || typeof d !== "object") return "The request is empty.";
  if (typeof d.instruction !== "string" || !d.instruction.trim()) return "Tell iLA what to do with this email.";
  if (d.instruction.length > 4000) return "The instruction is too long.";
  if (!d.email || typeof d.email !== "object") return "The email is missing.";
  if ((d.pdfs || []).length > 3) return "Too many PDF files.";
  return "";
}

app.http("teach", {
  methods: ["POST"],
  authLevel: "anonymous",
  handler: async (request, context) => {
    const reply = (status, body) => ({ status, jsonBody: body });
    try {
      const caller = await verifyCaller(request);
      const raw = await request.text();
      if (raw.length > MAX_BODY) return reply(413, { error: "The email or its files are too large to teach from." });
      let d;
      try { d = JSON.parse(raw); } catch { return reply(400, { error: "The request could not be read." }); }
      const problem = checkRequest(d);
      if (problem) return reply(400, { error: problem });

      const client = new Anthropic();   // reads ANTHROPIC_API_KEY from the app settings
      const response = await client.beta.messages.parse({
        model: MODEL,
        max_tokens: 16000,
        betas: ["server-side-fallback-2026-07-01"],
        fallbacks: "default",          // if the model declines, another Claude model answers in the same call
        thinking: { type: "adaptive" },
        output_config: { effort: EFFORT, format: zodOutputFormat(Recipe) },
        system: SYSTEM,
        messages: [{ role: "user", content: userContent(d) }],
      });

      context.log(`teach caller=${String(caller).slice(0, 8)} model=${response.model} in=${response.usage.input_tokens} out=${response.usage.output_tokens} stop=${response.stop_reason}`);
      if (response.stop_reason === "refusal") return reply(422, { error: "iLA could not work on this email. Try describing the task differently." });
      if (response.stop_reason === "max_tokens" || !response.parsed_output) return reply(502, { error: "iLA's answer was cut short. Try again, or describe a smaller task." });
      return reply(200, { recipe: response.parsed_output });
    } catch (e) {
      if (e.status === 401) return reply(401, { error: e.message });
      if (e instanceof Anthropic.RateLimitError) return reply(429, { error: "iLA is busy. Try again in a minute." });
      if (e instanceof Anthropic.AuthenticationError) { context.error("Claude API key rejected"); return reply(500, { error: "iLA's AI service is not set up correctly." }); }
      if (e instanceof Anthropic.APIConnectionError) return reply(502, { error: "iLA's AI service could not be reached. Try again." });
      if (e instanceof Anthropic.APIError) { context.error(`Claude API ${e.status}: ${e.message}`); return reply(502, { error: "iLA's AI service returned an error. Try again." }); }
      context.error(e.message);
      return reply(500, { error: "Something went wrong while teaching." });
    }
  },
});

module.exports = { Recipe, SYSTEM, userContent, checkRequest };

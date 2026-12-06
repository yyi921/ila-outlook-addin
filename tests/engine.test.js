/* Run with:  node --test tests/engine.test.js   (no install needed; uses the vendored libraries) */
const test = require("node:test");
const assert = require("node:assert");
const path = require("node:path");
const E = require("../docs/engine.js");
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const PDFLib = require("../docs/vendor/pdf-lib.min.js");
const pdfjsLib = require("../docs/vendor/pdf.min.js");
pdfjsLib.GlobalWorkerOptions.workerSrc = path.join(__dirname, "../docs/vendor/pdf.worker.min.js");
const ctx = { XLSX, pdfjsLib, PDFLib, today: "2026-12-05" };

function stockTransferXlsx() {
  const ws = XLSX.utils.aoa_to_sheet([
    ["Stock transfer", "", "", "", ""],
    ["Date", "Item", "From", "To", "Qty", "Unit Cost"],
    [new Date(Date.UTC(2026, 10, 30)), "Widget A", "MAIN", "SHOP", 10, 2.5],
    [new Date(Date.UTC(2026, 10, 30)), "Widget B", "MAIN", "SHOP", 3, 0.1],
    ["", "", "", "", "", ""],
    [new Date(Date.UTC(2026, 11, 1)), "Gadget, large", "SHOP", "MAIN", 1, "1,200.00"],
  ], { cellDates: true });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Transfers");
  return new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" }));
}
const att = (name, bytes) => ({ name, size: bytes.length, getBytes: async () => bytes });
const email = (over) => Object.assign({
  subject: "Stock transfer 30 Nov", from: { name: "Sam Store", address: "sam@warehouse.example" },
  received: "2026-12-01T03:00:00Z", bodyText: "Hi, please journal the attached stock transfer. Thanks",
  attachments: [att("stock-transfer.xlsx", stockTransferXlsx())],
}, over);

const journal = {
  schema: 1, name: "Stock transfer journal", mode: "manual",
  criteria: { senders: ["warehouse.example"], subjectKeywords: ["stock transfer"], bodyKeywords: ["journal"],
              attachments: [{ ext: "xlsx", nameKeywords: ["stock"] }] },
  inputs: [
    { name: "src", kind: "table", source: "attachment", ext: "xlsx", nameContains: "stock", sheet: "", headerRow: 2, pattern: "" },
    { name: "accounts", kind: "table", source: "control", ext: "csv", nameContains: "accounts.csv", sheet: "", headerRow: 1, pattern: "" },
  ],
  fields: [{ name: "ref", from: "subject", input: "", pattern: "transfer\\s+(.+)$", type: "text", optional: false }],
  outputs: [{
    filename: "journal.csv", format: "csv", includeHeader: true,
    headers: ["Date", "Account", "Description", "Debit", "Credit"],
    lines: [
      { rowsFrom: "src", where: "", values: ['date([Date], "DD/MM/YYYY")', 'lookup("accounts", "Location", [To], "Account")', '"Transfer " & [Item] & " " & ref', "fixed([Qty] * [Unit Cost], 2)", '""'] },
      { rowsFrom: "src", where: "", values: ['date([Date], "DD/MM/YYYY")', 'lookup("accounts", "Location", [From], "Account")', '"Transfer " & [Item] & " " & ref', '""', "fixed([Qty] * [Unit Cost], 2)"] },
    ],
  }],
  reply: { body: "Journal for {count(\"src\")} transfers attached, total {fixed(sum(\"src\", \"Qty\"), 0)} units." },
};
const controlFiles = [{ name: "accounts.csv", bytes: new TextEncoder().encode("Location,Account\nMAIN,1300\nSHOP,1310\n") }];

test("runs the stock transfer journal", async () => {
  const r = await E.run(journal, email(), Object.assign({ controlFiles }, ctx));
  const csv = new TextDecoder().decode(r.outputs[0].bytes).trim().split("\r\n");
  assert.deepStrictEqual(csv, [
    "Date,Account,Description,Debit,Credit",
    "30/11/2026,1310,Transfer Widget A 30 Nov,25.00,",
    "30/11/2026,1310,Transfer Widget B 30 Nov,0.30,",
    '01/12/2026,1300,"Transfer Gadget, large 30 Nov",1200.00,',
    "30/11/2026,1300,Transfer Widget A 30 Nov,,25.00",
    "30/11/2026,1300,Transfer Widget B 30 Nov,,0.30",
    '01/12/2026,1310,"Transfer Gadget, large 30 Nov",,1200.00',
  ]);
  assert.strictEqual(r.replyBody, "Journal for 3 transfers attached, total 14 units.");
  assert.strictEqual(r.outputs[0].filename, "journal.csv");
});

test("same input gives the same output, and xlsx / xls outputs open", async () => {
  const a = await E.run(journal, email(), Object.assign({ controlFiles }, ctx));
  const b = await E.run(journal, email(), Object.assign({ controlFiles }, ctx));
  assert.deepStrictEqual(a.outputs[0].rows, b.outputs[0].rows);
  for (const format of ["xlsx", "xls"]) {
    const rec = JSON.parse(JSON.stringify(journal));
    rec.outputs[0].format = format; rec.outputs[0].filename = "journal";
    const r = await E.run(rec, email(), Object.assign({ controlFiles }, ctx));
    assert.strictEqual(r.outputs[0].filename, "journal." + format);
    const grid = E.readWorkbook(r.outputs[0].bytes, r.outputs[0].filename, ctx)[0].grid;
    assert.strictEqual(grid.length, 7);
    assert.strictEqual(grid[1][1], "1310");
    assert.strictEqual(grid[1][3], "25.00");
  }
});

test("ranks processes by how closely the email fits", () => {
  const other = { recipe: { name: "Supplier statement", criteria: { senders: ["supplier.example"], subjectKeywords: ["statement"], bodyKeywords: [], attachments: [{ ext: "pdf", nameKeywords: [] }] }, inputs: [] } };
  const partial = { recipe: { name: "Any stock email", criteria: { senders: [], subjectKeywords: ["stock", "adjustment"], bodyKeywords: [], attachments: [] }, inputs: [] } };
  const ranked = E.rank([other, partial, { recipe: journal }], email());
  assert.deepStrictEqual(ranked.map((r) => r.process.recipe.name), ["Stock transfer journal", "Any stock email", "Supplier statement"]);
  assert.strictEqual(ranked[0].match.score, 1);
  assert.strictEqual(ranked[1].match.score, 0.5);
  assert.strictEqual(ranked[2].match.score, 0);
  assert.ok(ranked[0].match.isMatch && ranked[0].match.runnable);

  const wrongSender = E.score(journal, email({ from: { name: "X", address: "x@other.example" } }));
  assert.strictEqual(wrongSender.score, 0.7);
  const noFile = E.score(journal, email({ attachments: [] }));
  assert.strictEqual(noFile.runnable, false);
  assert.deepStrictEqual(noFile.missing, ["stock.xlsx"]);
});

test("reads values from PDF text and from attachment names", async () => {
  const doc = await PDFLib.PDFDocument.create();
  const page = doc.addPage([400, 300]);
  const font = await doc.embedFont(PDFLib.StandardFonts.Helvetica);
  [["Remittance advice", 260], ["Invoice INV-1001   $1,250.00", 230], ["Invoice INV-1002   $80.50", 215], ["Paid on 28 Nov 2026", 190]]
    .forEach(([t, y]) => page.drawText(t, { x: 30, y, size: 11, font }));
  const pdf = await doc.save();
  const recipe = {
    schema: 1, name: "Remittance", mode: "manual",
    criteria: { senders: [], subjectKeywords: ["remittance"], bodyKeywords: [], attachments: [{ ext: "pdf", nameKeywords: [] }] },
    inputs: [
      { name: "adv", kind: "lines", source: "attachment", ext: "pdf", nameContains: "", sheet: "", headerRow: 0, pattern: "Invoice\\s+(?<Invoice>INV-\\d+)\\s+\\$(?<Amount>[\\d,.]+)" },
      { name: "pdfs", kind: "files", source: "attachment", ext: "pdf", nameContains: "", sheet: "", headerRow: 0, pattern: "" },
    ],
    fields: [
      { name: "paid", from: "text", input: "adv", pattern: "Paid on (.+)", type: "date", optional: false },
      { name: "ddta", from: "attachmentName", input: "adv", pattern: "DDTA (\\d+)", type: "text", optional: false },
    ],
    outputs: [{ filename: "receipts {date(paid, \"YYMMDD\")}", format: "csv", includeHeader: true, headers: ["Invoice", "Amount", "Paid", "Ref"],
      lines: [
        { rowsFrom: "adv", where: "num([Amount]) > 100", values: ["[Invoice]", "num([Amount])", "paid", '"DDTA" & ddta'] },
        { rowsFrom: "pdfs", where: "", values: ['match([Name], "\\$([\\d,]+)")', "rownum()", '""', '""'] },
      ] }],
    reply: { body: "" },
  };
  const r = await E.run(recipe, email({ subject: "Remittance", attachments: [att("DDTA 1551 - 261119 GRIGGS Jody $15,000 DDTA#1551.pdf", pdf)] }), ctx);
  assert.strictEqual(r.outputs[0].filename, "receipts 261128.csv");
  assert.deepStrictEqual(r.outputs[0].rows, [["INV-1001", "1250", "2026-11-28", "DDTA1551"], ["15,000", "1", "", ""]]);
});

test("explains what is wrong in plain words", async () => {
  const bad = JSON.parse(JSON.stringify(journal));
  bad.outputs[0].lines[0].values[3] = "[Quantity] * [Unit Cost]";
  await assert.rejects(E.run(bad, email(), Object.assign({ controlFiles }, ctx)), /row 1 of src: Column "Quantity" was not found in src\. Columns: Date, Item/);
  await assert.rejects(E.run(journal, email(), ctx), /Control file "accounts.csv" is not saved/);
  const broken = JSON.parse(JSON.stringify(journal));
  broken.outputs[0].lines[1].values.pop();
  broken.fields[0].name = "subject";
  assert.deepStrictEqual(E.validate(broken), ['Field 1 (subject): "subject" is a built-in name.', "Output 1 (journal.csv), line 2: has 4 values for 5 columns."]);
  assert.deepStrictEqual(E.validate(journal), []);
});

test("describes a process and digests files for teaching", async () => {
  const d = E.describe(journal);
  assert.deepStrictEqual(d.criteria, ["From warehouse.example", 'Subject contains "stock transfer"', 'Body contains "journal"', 'Has a .xlsx attachment named like "stock"']);
  assert.strictEqual(d.steps[0], "Read the rows of the stock.xlsx attachment.");
  const dig = await E.digestFile("stock-transfer.xlsx", stockTransferXlsx(), ctx);
  assert.strictEqual(dig.sheets[0].name, "Transfers");
  assert.match(dig.sheets[0].firstRows, /2026-11-30,Widget A,MAIN,SHOP,10,2.5/);
});

async function textPdf(lines) {
  const doc = await PDFLib.PDFDocument.create();
  const page = doc.addPage([400, 300]);
  const font = await doc.embedFont(PDFLib.StandardFonts.Helvetica);
  lines.forEach((t, i) => page.drawText(t, { x: 30, y: 260 - i * 18, size: 11, font }));
  return doc.save();
}
const pageCount = async (bytes) => (await PDFLib.PDFDocument.load(bytes)).getPageCount();

const invoice = {
  schema: 1, name: "Invoice from order", mode: "manual",
  criteria: { senders: [], subjectKeywords: ["order"], bodyKeywords: [], attachments: [{ ext: "xlsx", nameKeywords: [] }] },
  inputs: [
    { name: "src", kind: "table", source: "attachment", ext: "xlsx", nameContains: "", sheet: "", headerRow: 2, pattern: "" },
    { name: "scans", kind: "files", source: "attachment", ext: "pdf", nameContains: "", sheet: "", headerRow: 0, pattern: "" },
  ],
  fields: [{ name: "buyer", from: "body", input: "", pattern: "invoice to ([^\\s]+@[^\\s]+)", type: "text", optional: false }],
  outputs: [{
    filename: "Invoice {ref}", format: "pdf", includeHeader: true, title: "Tax invoice {ref}",
    details: [{ label: "Invoice date", value: 'date(received, "DD/MM/YYYY")' }, { label: "Bill to", value: "senderName & \" – \" & buyer" }],
    headers: ["Item", "Description", "Qty", "Amount"],
    lines: [{ rowsFrom: "src", where: "", values: ["[Item]", '"Transfer from " & [From] & " to " & [To] & " as requested, including a much longer description that has to wrap onto another line of the table"', "[Qty]", "fixed([Qty] * [Unit Cost], 2)"] }],
    footer: [{ label: "Total", value: 'fixed(sum("src", "Qty"), 2)' }],
    template: "", splitBy: "", append: "scans",
  }],
  reply: { to: "{buyer}; accounts@buyer.example", body: "Invoice attached." },
};
invoice.fields.push({ name: "ref", from: "subject", input: "", pattern: "order\\s+(\\S+)", type: "text", optional: false });

test("builds a PDF, adds the emailed PDF after it and addresses the draft", async () => {
  const scan = await textPdf(["Signed delivery docket"]);
  const mail = email({ subject: "Order PO-77", bodyText: "Please invoice to pat@buyer.example today", attachments: [att("order.xlsx", stockTransferXlsx()), att("docket.pdf", scan)] });
  const r = await E.run(invoice, mail, ctx);
  const o = r.outputs[0];
  assert.strictEqual(o.filename, "Invoice PO-77.pdf");
  assert.strictEqual(o.mime, "application/pdf");
  assert.deepStrictEqual(r.replyTo, ["pat@buyer.example", "accounts@buyer.example"]);
  assert.deepStrictEqual(o.appended, ["docket.pdf"]);
  assert.strictEqual(await pageCount(o.bytes), 2);
  const text = (await E.readPdfText(o.bytes, ctx)).text;
  for (const want of ["Tax invoice PO-77", "Invoice date", "01/12/2026", "Sam Store - pat@buyer.example", "Widget A", "1200.00", "onto another line", "Total", "14.00", "Signed delivery docket"])
    assert.ok(text.includes(want), `PDF is missing "${want}" in:\n${text}`);
  assert.match(E.describe(invoice).steps.join("\n"), /Build Invoice \{ref\} \(pdf\): one line per row of src\. Add the PDF from the email after it\.\nSave a draft addressed to \{buyer\}; accounts@buyer\.example/);

  const many = JSON.parse(JSON.stringify(invoice));
  many.outputs[0].append = "";
  const ws = XLSX.utils.aoa_to_sheet([[""], ["Item", "From", "To", "Qty", "Unit Cost"]].concat(Array.from({ length: 90 }, (x, i) => ["Item " + i, "A", "B", 1, 2])));
  const wb = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(wb, ws, "S");
  const big = await E.run(many, email({ subject: "Order X", bodyText: "invoice to a@b.co", attachments: [att("o.xlsx", new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" })))] }), ctx);
  assert.ok((await pageCount(big.outputs[0].bytes)) >= 3, "a long table runs onto more pages");

  const bad = JSON.parse(JSON.stringify(invoice)); bad.reply.to = "Pat Buyer";
  await assert.rejects(E.run(bad, mail, ctx), /cannot be addressed to "Pat Buyer"/);
});

test("fills a PDF form template, one PDF per attachment", async () => {
  const tdoc = await PDFLib.PDFDocument.create();
  const tpage = tdoc.addPage([400, 300]);
  const form = tdoc.getForm();
  ["Invoice No", "Patron", "Amount"].forEach((n, i) => form.createTextField(n).addToPage(tpage, { x: 120, y: 240 - i * 40, width: 200, height: 20 }));
  const template = { name: "invoice-template.pdf", bytes: await tdoc.save() };
  const dig = await E.digestFile(template.name, template.bytes, ctx);
  assert.deepStrictEqual(dig.formFields, ["Invoice No", "Patron", "Amount"]);

  const recipe = {
    schema: 1, name: "DDTA invoices", mode: "manual",
    criteria: { senders: [], subjectKeywords: ["ddta"], bodyKeywords: [], attachments: [{ ext: "pdf", nameKeywords: ["ddta"] }] },
    inputs: [{ name: "ddtas", kind: "files", source: "attachment", ext: "pdf", nameContains: "DDTA", sheet: "", headerRow: 0, pattern: "" }],
    fields: [],
    outputs: [{
      filename: 'DDTA{match([Name], "DDTA (\\d+)")}', format: "pdf", includeHeader: true, title: "", headers: [], lines: [],
      details: [{ label: "Invoice No", value: '"DDTA" & match([Name], "DDTA (\\d+)")' }, { label: "patron", value: 'match([Name], "\\d{6} (.+?) \\$")' }, { label: "Amount", value: 'fixed(num(match([Name], "\\$([\\d,]+)")), 2)' }],
      footer: [], template: "invoice-template.pdf", splitBy: "ddtas", append: "ddtas",
    }],
    reply: { to: "", body: "" },
  };
  assert.deepStrictEqual(E.validate(recipe), []);
  const mail = email({ subject: "DDTA", attachments: [
    att("DDTA 1551 - 261119 GRIGGS Jody $15,000 DDTA#1551.pdf", await textPdf(["scan 1551"])),
    att("DDTA 1552 - 261119 GRIGGS Jody $5,000 DDTA#1552.pdf", await textPdf(["scan 1552"])),
    att("notes.pdf", await textPdf(["other"])),
  ] });
  const r = await E.run(recipe, mail, { controlFiles: [template], ...ctx });
  assert.deepStrictEqual(r.outputs.map((o) => o.filename), ["DDTA1551.pdf", "DDTA1552.pdf"]);
  assert.deepStrictEqual(r.replyTo, []);
  const second = (await E.readPdfText(r.outputs[1].bytes, ctx)).text;
  for (const want of ["DDTA1552", "GRIGGS Jody", "5000.00", "scan 1552"]) assert.ok(second.includes(want), `missing "${want}" in:\n${second}`);
  assert.ok(!second.includes("scan 1551"));
  assert.strictEqual(await pageCount(r.outputs[1].bytes), 2);

  recipe.outputs[0].details[0].label = "Number";
  await assert.rejects(E.run(recipe, mail, { controlFiles: [template], ...ctx }), /has no field called "Number"\. Its fields: Invoice No, Patron, Amount\./);
});

/* Run with:  node --test tests/engine.test.js   (no install needed; uses the vendored libraries) */
const test = require("node:test");
const assert = require("node:assert");
const path = require("node:path");
const E = require("../docs/engine.js");
const XLSX = require("../docs/vendor/xlsx.full.min.js");
const PDFLib = require("../docs/vendor/pdf-lib.min.js");
const pdfjsLib = require("../docs/vendor/pdf.min.js");
pdfjsLib.GlobalWorkerOptions.workerSrc = path.join(__dirname, "../docs/vendor/pdf.worker.min.js");
const ctx = { XLSX, pdfjsLib, today: "2026-12-05" };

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

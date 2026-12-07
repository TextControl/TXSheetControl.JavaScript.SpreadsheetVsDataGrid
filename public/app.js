import { quote } from "./models.mjs";
const { Spreadsheet, StreamType } = TXTextControl.TXSheetControl;
const status = document.getElementById("status");
const licenseResponse = await fetch("/license");
if (!licenseResponse.ok) throw new Error("Provide tx-sheet-control.license.");
const editor = new Spreadsheet(document.getElementById("sheet"), {
  license: await licenseResponse.text(),
  locale: "en-US",
  fontCatalogURL: "/sheet/fonts/catalog.json",
  fontBaseURL: "/sheet/fonts/",
  ribbon: { layout: "compact" },
});
await editor.ready;
const sheet = quote(editor.workbook);
async function report() {
  status.textContent =
    "Subtotal: " +
    sheet.cell("E9").displayText +
    " · Discount: " +
    sheet.cell("E10").displayText +
    " · Total: " +
    sheet.cell("E11").displayText +
    " · " +
    sheet.cell("E12").displayText;
  document.getElementById("formula").textContent =
    "E11 = E9-E10 · B5 = " + sheet.cell("B5").formula;
}
editor.workbook.onChange(() => {
  void report();
});
document.getElementById("update").onclick = () => {
  sheet.cell("C5").setValue(8);
  void report();
};
document.getElementById("error").onclick = () => {
  sheet.cell("A5").setText("MISSING");
  void report();
};
document.getElementById("restore").onclick = () => {
  sheet.cell("A5").setText("CONS");
  sheet.cell("C5").setValue(4);
  void report();
};
document.getElementById("export").onclick = async () => {
  try {
    const bytes = await editor.save(StreamType.SpreadsheetML);
    const url = URL.createObjectURL(new Blob([bytes]));
    const link = Object.assign(document.createElement("a"), {
      href: url,
      download: "quotation.xlsx",
    });
    link.click();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  } catch (error) {
    status.textContent = error.message;
  }
};
const orders = [
  {
    id: "SO-1042",
    customer: "Alpine Retail",
    status: "Approved",
    amount: 1030,
  },
  { id: "SO-1043", customer: "Contoso", status: "Draft", amount: 350 },
];
// Render text safely; business records keep stable IDs independent of table position.
for (const order of orders) {
  const row = document.createElement("tr");
  for (const value of [
    order.id,
    order.customer,
    order.status,
    order.amount.toLocaleString("en-US", {
      style: "currency",
      currency: "USD",
    }),
  ]) {
    const cell = document.createElement("td");
    cell.textContent = String(value);
    row.append(cell);
  }
  document.getElementById("records").append(row);
}
await report();

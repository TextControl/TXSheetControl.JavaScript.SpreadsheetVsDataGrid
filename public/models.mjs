// Shared, runnable workbook examples. All data is synthetic.
export function sales(workbook) {
  const sheet = workbook.sheets.at(0);
  sheet.rename("Sales");
  sheet.range("A1:F1").merge();
  sheet.cell("A1").setText("NORTHWIND · SALES REPORT");
  sheet.cell("A2").setText("December 2026 · All amounts in USD");
  sheet.range("A4:F8").setValues([
    ["Date", "Customer", "Product", "Quantity", "Unit price", "Revenue"],
    [46361, "Alpine Retail", "Consulting", 4, 125, null],
    [46362, "Contoso", "Training", 2, 175, null],
    [46363, "Fabrikam", "Support", 6, 45, null],
    [46364, "Northwind", "Hosting", 12, 15, null],
  ]);
  for (let r = 5; r <= 8; r++) sheet.cell(`F${r}`).setFormula(`=D${r}*E${r}`);
  sheet.cell("E10").setText("Total");
  sheet.cell("F10").setFormula("=SUM(F5:F8)");
  sheet.range("A5:A8").format({ numberFormatCode: "yyyy-mm-dd" });
  sheet.range("E5:F10").format({ numberFormatCode: "$#,##0.00" });
  decorate(sheet, "A4:F4", [135, 175, 180, 115, 130, 140]);
  sheet.range("E10:F10").format({ bold: true, fillColor: "#d9f4ed" });
  const notes = workbook.sheets.add("Notes");
  notes.cell("A1").setText("Prepared for the December planning meeting.");
  notes.columns.at(0).setWidth({ pixels: 560 });
  return sheet;
}
export function decorate(sheet, heading, widths) {
  sheet
    .range(heading)
    .format({ bold: true, fillColor: "#762060", textColor: "#ffffff" });
  sheet.cell("A1").format({ bold: true, fontSize: 19, textColor: "#512178" });
  widths.forEach((pixels, i) => sheet.columns.at(i).setWidth({ pixels }));
}
export function quote(workbook) {
  const catalog = workbook.sheets.add("Catalog");
  catalog.range("A1:C4").setValues([
    ["SKU", "Description", "Price"],
    ["CONS", "Consulting", 125],
    ["TRAIN", "Training", 175],
    ["HOST", "Hosting", 15],
  ]);
  decorate(catalog, "A1:C1", [130, 200, 130]);
  catalog.range("C2:C4").format({ numberFormatCode: "$#,##0.00" });
  const sheet = workbook.sheets.at(0);
  sheet.rename("Quotation");
  sheet.range("A1:E1").merge();
  sheet.cell("A1").setText("QUOTATION CALCULATOR");
  sheet.cell("A2").setText("Edit a SKU or quantity. Prices come from Catalog.");
  sheet.range("A4:E7").setValues([
    ["SKU", "Description", "Quantity", "Unit price", "Amount"],
    ["CONS", null, 4, null, null],
    ["TRAIN", null, 2, null, null],
    ["HOST", null, 12, null, null],
  ]);
  for (let r = 5; r <= 7; r++) {
    sheet
      .cell(`B${r}`)
      .setFormula(`=XLOOKUP(A${r},Catalog!A2:A4,Catalog!B2:B4)`);
    sheet
      .cell(`D${r}`)
      .setFormula(`=XLOOKUP(A${r},Catalog!A2:A4,Catalog!C2:C4)`);
    sheet.cell(`E${r}`).setFormula(`=C${r}*D${r}`);
  }
  sheet
    .range("D9:D12")
    .setValues([["Subtotal"], ["Discount"], ["Total"], ["Status"]]);
  sheet.cell("E9").setFormula("=SUM(E5:E7)");
  sheet.cell("E10").setFormula("=IF(E9>=1000,E9*0.1,0)");
  sheet.cell("E11").setFormula("=E9-E10");
  sheet
    .cell("E12")
    .setFormula('=IFERROR(IF(E11>0,"Ready","Check quantity"),"Check SKU")');
  sheet.range("D5:E11").format({ numberFormatCode: "$#,##0.00" });
  sheet.range("A5:A7").format({ fillColor: "#def7ee" });
  sheet.range("C5:C7").format({ fillColor: "#def7ee" });
  sheet.range("D11:E11").format({ bold: true, fillColor: "#d9f4ed" });
  decorate(sheet, "A4:E4", [125, 220, 130, 160, 160]);
  return sheet;
}
export function purchaseOrder(workbook) {
  const sheet = workbook.sheets.at(0);
  sheet.rename("Purchase order");
  sheet.range("A1:F1").merge();
  sheet.cell("A1").setText("PURCHASE ORDER · CONTROLLED INPUT");
  sheet
    .cell("A2")
    .setText("Choose a department, enter a quantity and a delivery date.");
  sheet.range("A4:F7").setValues([
    ["Item", "Department", "Quantity", "Delivery date", "Unit price", "Amount"],
    ["Laptop", "Engineering", 2, 46373, 1299, null],
    ["Monitor", "Finance", 4, 46375, 249, null],
    ["Dock", "Operations", 3, 46378, 129, null],
  ]);
  for (let r = 5; r <= 7; r++) sheet.cell(`F${r}`).setFormula(`=C${r}*E${r}`);
  sheet.cell("E9").setText("Total");
  sheet.cell("F9").setFormula("=SUM(F5:F7)");
  sheet.range("D5:D7").format({ numberFormatCode: "yyyy-mm-dd" });
  sheet.range("E5:F9").format({ numberFormatCode: "$#,##0.00" });
  sheet.range("B5:D7").format({ fillColor: "#def7ee" });
  decorate(sheet, "A4:F4", [170, 175, 120, 165, 140, 145]);
  return sheet;
}
export function validation(sheet) {
  const messages = {
    allowBlank: false,
    showInputMessage: true,
    showErrorMessage: true,
    errorStyle: "stop",
  };
  sheet.validation.set("B5:B7", {
    ...messages,
    type: "list",
    values: ["Engineering", "Finance", "Operations"],
    showDropdown: true,
    inputTitle: "Department",
    inputMessage: "Choose one of the three departments.",
    errorTitle: "Unknown department",
    errorMessage: "Select Engineering, Finance or Operations.",
  });
  sheet.validation.set("C5:C7", {
    ...messages,
    type: "whole",
    operator: "between",
    formula1: "1",
    formula2: "100",
    inputTitle: "Quantity",
    inputMessage: "Enter a whole number from 1 to 100.",
    errorTitle: "Quantity out of range",
    errorMessage: "Enter a whole number from 1 to 100.",
  });
  sheet.validation.set("D5:D7", {
    ...messages,
    type: "date",
    operator: "between",
    formula1: "DATE(2026,12,1)",
    formula2: "DATE(2026,12,31)",
    inputTitle: "December delivery",
    inputMessage: "Choose a date in December 2026.",
    errorTitle: "Date outside period",
    errorMessage: "Delivery must be in December 2026.",
  });
}
export function protect(sheet) {
  sheet.range("A1:F100").format({ locked: true });
  sheet.range("B5:E7").format({ locked: false, fillColor: "#def7ee" });
  sheet.range("F5:F9").format({ locked: true });
  sheet.protection.protect({
    allowSelectLockedCells: true,
    allowSelectUnlockedCells: true,
    allowFormatCells: false,
    allowInsertRows: false,
    allowDeleteRows: false,
    allowEditObjects: false,
  });
}

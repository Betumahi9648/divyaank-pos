function doGet() {
  return HtmlService.createHtmlOutputFromFile('Indexv3');
}

function getMenu() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Menu");

  const data = sheet.getRange(2,1,sheet.getLastRow()-1,4).getValues();

  return data
    .filter(r => r[3] == "Yes")
    .map(r => ({
      name: r[0],
      price: r[1],
      category: r[2]
    }));

}
function getNextInvoiceNo() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Invoices");

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) return "DIV00201";

  const lastInvoice = sheet.getRange(lastRow, 1).getValue().toString();

  const num = parseInt(lastInvoice.replace("DIV", "")) + 1;

  return "DIV" + ("00000" + num).slice(-5);

}


function saveInvoice(data) {

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Invoices");

  const lastRow = sheet.getLastRow();

  let invoiceNo;

  if (lastRow <= 1) {

    invoiceNo = "DIV00203";

  } else {

    const lastInvoice = sheet.getRange(lastRow, 1).getValue().toString();

    const num = parseInt(lastInvoice.replace("DIV", "")) + 1;

    invoiceNo = "DIV" + ("00000" + num).slice(-5);

  }

  const date = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "dd MMM yyyy"
  );

  sheet.getRange(lastRow + 1, 1, 1, 6).setValues([[
    invoiceNo,
    date,
    data.customer,
    data.total,
    "Pending"
  ]]);

  SpreadsheetApp.flush();
saveCustomer(data.customer, data.mobile);
  return invoiceNo;

}
function saveCustomer(name, mobile) {

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Customers");

  const lastRow = sheet.getLastRow();

  if (lastRow > 1) {

    const data = sheet.getRange(2, 1, lastRow - 1, 4).getValues();

    for (let i = 0; i < data.length; i++) {

      if (data[i][2].toString() == mobile.toString()) {

        sheet.getRange(i + 2, 2).setValue(name);
        sheet.getRange(i + 2, 4).setValue(new Date());

        return;
      }

    }

  }

  const customerId = "CUST" + ("0000" + lastRow).slice(-4);

  sheet.appendRow([
    customerId,
    name,
    mobile,
    new Date()
  ]);

}

function getCustomers() {

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Customers");

  const lastRow = sheet.getLastRow();

  if (lastRow <= 1) return [];

  const data = sheet.getRange(2, 2, lastRow - 1, 2).getValues();

  return data.map(function(row) {
    return {
      name: row[0],
      mobile: row[1]
    };
  });

}
function getCurrentInvoiceNo() {
  return getNextInvoiceNo();
}

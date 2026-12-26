// =====================================================================
// RATNADEEP SAREE STORE — Live Stock & Billing Web App
// Runs entirely on Google Apps Script + a Google Sheet. No AI, no
// external API, nothing to maintain beyond this one free Google account.
// =====================================================================

var SHEET_NAME = "Products";

// >>> CHANGE THIS to the real store owner's Gmail address before using <<<
var OWNER_EMAIL = "OWNER_EMAIL_HERE@gmail.com";

// GST slabs by fabric type. "low" applies at or below Rs 1000 per piece,
// "high" applies above Rs 1000. Add a new fabric here any time.
var GST_RULES = {
  "Silk":                 { low: 0.05, high: 0.05 },
  "Cotton":                { low: 0.05, high: 0.12 },
  "Synthetic":             { low: 0.05, high: 0.12 },
  "Georgette":             { low: 0.05, high: 0.12 },
  "Designer/Embroidered":  { low: 0.12, high: 0.18 }
};

function calcGstRate(fabric, price) {
  var rule = GST_RULES[fabric] || { low: 0.05, high: 0.12 };
  return price > 1000 ? rule.high : rule.low;
}

// Columns: ID | Name | Fabric | Cost Price | Selling Price | GST Rate |
//          Stock | Reorder Level | Status | Alert Sent
function getSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(["ID", "Name", "Fabric", "Cost Price", "Selling Price",
      "GST Rate", "Stock", "Reorder Level", "Status", "Alert Sent"]);
  }
  return sheet;
}

// Serves the web app's single page.
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Ratnadeep Saree Store")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function getProducts() {
  var sheet = getSheet();
  var data = sheet.getDataRange().getValues();
  var products = [];
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    if (row[0] === "" || row[0] === undefined) continue;
    products.push({
      id: row[0],
      name: row[1],
      fabric: row[2],
      costPrice: row[3],
      sellingPrice: row[4],
      gstRate: row[5],
      stock: row[6],
      reorderLevel: row[7],
      status: row[8]
    });
  }
  return products;
}

function addProduct(product) {
  var sheet = getSheet();
  var id = "SR" + new Date().getTime();
  var price = Number(product.sellingPrice);
  var gstRate = calcGstRate(product.fabric, price);
  var stock = Number(product.stock);
  var reorder = Number(product.reorderLevel) || 0;
  var status = stock <= reorder ? "LOW STOCK" : "OK";

  sheet.appendRow([id, product.name, product.fabric, Number(product.costPrice) || 0,
    price, gstRate, stock, reorder, status, ""]);

  if (status === "LOW STOCK") {
    sendLowStockEmail(product.name, stock, reorder);
    setAlertFlag(id, "SENT");
  }
  return { success: true };
}

function sellProduct(id, qty) {
  qty = Number(qty);
  var sheet = getSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      var row = i + 1;
      var newStock = Math.max(0, Number(data[i][6]) - qty);
      var reorder = Number(data[i][7]);
      var status = newStock <= reorder ? "LOW STOCK" : "OK";
      sheet.getRange(row, 7).setValue(newStock);
      sheet.getRange(row, 9).setValue(status);

      if (status === "LOW STOCK" && data[i][9] !== "SENT") {
        sendLowStockEmail(data[i][1], newStock, reorder);
        sheet.getRange(row, 10).setValue("SENT");
      }
      return { success: true, newStock: newStock, status: status };
    }
  }
  return { success: false, error: "Product not found" };
}

function restockProduct(id, qty) {
  qty = Number(qty);
  var sheet = getSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      var row = i + 1;
      var newStock = Number(data[i][6]) + qty;
      var reorder = Number(data[i][7]);
      var status = newStock <= reorder ? "LOW STOCK" : "OK";
      sheet.getRange(row, 7).setValue(newStock);
      sheet.getRange(row, 9).setValue(status);
      if (status === "OK") {
        // reset the alert flag so a future low-stock dip emails again
        sheet.getRange(row, 10).setValue("");
      }
      return { success: true, newStock: newStock, status: status };
    }
  }
  return { success: false, error: "Product not found" };
}

function deleteProduct(id) {
  var sheet = getSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  return { success: false };
}

function setAlertFlag(id, value) {
  var sheet = getSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][0] === id) {
      sheet.getRange(i + 1, 10).setValue(value);
      return;
    }
  }
}

function sendLowStockEmail(name, stock, reorder) {
  var subject = (stock === 0 ? "OUT OF STOCK: " : "Low Stock: ") + name;
  var body =
    "Automatic alert from your Ratnadeep Saree Store stock system.\n\n" +
    "Item: " + name + "\n" +
    "Current stock: " + stock + "\n" +
    "Reorder level: " + reorder + "\n\n" +
    (stock === 0
      ? "This saree is now completely out of stock."
      : "This saree has reached your reorder level.") +
    "\n\nOpen your store system to update it:\n" + ScriptApp.getService().getUrl();

  MailApp.sendEmail(OWNER_EMAIL, subject, body);
}

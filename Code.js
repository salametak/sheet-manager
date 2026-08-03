// ثبت خودکار تاریخ در گوگل شیت
function onEdit(e) { 
  var sheet = e.source.getActiveSheet(); 
  var range = e.range; 
  var sheetName = sheet.getName(); 
  
  if (sheetName === 'خرید ها' || sheetName === 'پرداخت ها' || sheetName === 'خریدها' || sheetName === 'پرداختی‌ها' || sheetName === 'پذیرش مشتری') { 
    if (range.getColumn() === 2 && range.getRow() > 1 && range.getValue() !== '') { 
      var dateCell = sheet.getRange(range.getRow(), 1); 
      if (dateCell.getValue() === '') { 
        var todayShamsi = new Date().toLocaleDateString('fa-IR-u-nu-latn'); 
        dateCell.setValue(todayShamsi); 
      } 
    } 
  } 
} 

// بارگذاری صفحه وب‌اپلیکیشن
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('داشبورد مدیریت پروژه شیت')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

// دریافت لیست فروشندگان از شیت «فروشندگان»
function getVendors() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("فروشندگان");
  if (!sheet || sheet.getLastRow() < 2) return [];
  var data = sheet.getDataRange().getValues();
  var vendors = [];
  for (var i = 1; i < data.length; i++) {
    var vendorName = data[i][1]; // ستون B نام فروشنده
    if (vendorName) {
      vendors.push(vendorName);
    }
  }
  return vendors;
}

// ثبت خرید جدید (قلم‌به‌قلم)
function savePurchase(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("خرید ها");
  if (!sheet) {
    sheet = ss.insertSheet("خرید ها");
    sheet.appendRow(["تاریخ (شمسی)", "نام فروشنده", "شرح قطعات / فاکتور", "مبلغ کل فاکتور (تومان)", "وضعیت قطعه", "مبلغ قطعه (تومان)", "شماره فاکتور / توضیحات"]);
  }
  
  var totalPrice = Number(data.quantity) * Number(data.unitPrice);
  
  sheet.appendRow([
    "", 
    data.vendor,
    data.item,
    totalPrice,
    data.status,
    data.unitPrice,
    data.invoiceNumber || data.description
  ]);
  
  return "خرید قطعه با موفقیت ثبت شد!";
}

// ثبت پرداختی جدید
function savePayment(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("پرداخت ها");
  if (!sheet) {
    sheet = ss.insertSheet("پرداخت ها");
    sheet.appendRow(["تاریخ (شمسی)", "پرداخت شده به (فروشنده)", "از چه حسابی / بانک", "مبلغ پرداختی (تومان)", "شماره پیگیری / سند", "توضیحات"]);
  }
  
  sheet.appendRow([
    "", 
    data.vendor,
    data.bank,
    data.amount,
    data.trackingNumber,
    data.description
  ]);
  
  return "پرداختی با موفقیت ثبت شد!";
}

// ثبت پذیرش دستگاه مشتری (مطابق با ستون‌های شیت شما)
function saveCustomerRepair(data) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("پذیرش مشتری");
  
  if (!sheet) {
    sheet = ss.insertSheet("پذیرش مشتری");
    sheet.appendRow([
      "تاریخ پذیرش", "نام مشتری", "شماره تماس", "برند دستگاه", 
      "مدل دستگاه", "وضعیت دستگاه", "ایراد اظهار شده", "هزینه", 
      "وضعیت دستگاه", "قطعات مصرفی", "توضیحات"
    ]);
  }
  
  var todayShamsi = new Date().toLocaleDateString('fa-IR-u-nu-latn');
  
  sheet.appendRow([
    todayShamsi, 
    data.customerName,
    data.customerPhone,
    data.deviceBrand,
    data.deviceModel,
    data.deviceCondition,
    data.problem,
    data.agreedPrice,
    data.repairStatus,
    data.spareParts,
    data.repairNotes
  ]);
  
  return "پذیرش دستگاه مشتری با موفقیت ثبت شد!";
}

// خواندن لیست مشتریان ثبت‌شده جهت نمایش در داشبورد
function getCustomersList() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('پذیرش مشتری');
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
}

// خواندن اطلاعات انبار قطعات
function getInventory() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('انبار');
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn()).getValues();
}

// محاسبه خلاصه حساب فروشندگان
function getVendorSummary() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var vendors = getVendors();
  
  var purchaseSheet = ss.getSheetByName('خرید ها');
  var paymentSheet = ss.getSheetByName('پرداخت ها');
  
  var purchaseData = (purchaseSheet && purchaseSheet.getLastRow() > 1) ? purchaseSheet.getRange(2, 1, purchaseSheet.getLastRow() - 1, purchaseSheet.getLastColumn()).getValues() : [];
  var paymentData = (paymentSheet && paymentSheet.getLastRow() > 1) ? paymentSheet.getRange(2, 1, paymentSheet.getLastRow() - 1, paymentSheet.getLastColumn()).getValues() : [];
  
  var summary = [];
  
  vendors.forEach(function(vendorName) {
    var totalPurchases = 0;
    var totalPayments = 0;
    
    purchaseData.forEach(function(row) {
      if (row[1] === vendorName) {
        totalPurchases += Number(row[3]) || Number(row[5]) || 0;
      }
    });
    
    paymentData.forEach(function(row) {
      if (row[1] === vendorName) {
        totalPayments += Number(row[3]) || 0;
      }
    });
    
    var balance = totalPurchases - totalPayments;
    
    summary.push({
      vendor: vendorName,
      totalPurchases: totalPurchases,
      totalPayments: totalPayments,
      balance: balance
    });
  });
  
  return summary;
}
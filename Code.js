function onEdit(e) {				
var sheet = e.source.getActiveSheet();				
var range = e.range;				
var sheetName = sheet.getName();				
				
// اجرای خودکار برای شیت‌های خرید ها و پرداخت ها				
if (sheetName === 'خرید ها' || sheetName === 'پرداخت ها') {				
// اگر در ستون B (نام فروشنده) داده‌ای وارد شد و ستون تاریخ خالی بود				
if (range.getColumn() === 2 && range.getRow() > 1 && range.getValue() !== '') {				
var dateCell = sheet.getRange(range.getRow(), 1);				
if (dateCell.getValue() === '') {				
// ثبت خودکار تاریخ شمسی امروز				
var todayShamsi = new Date().toLocaleDateString('fa-IR-u-nu-latn');				
dateCell.setValue(todayShamsi);				
}				
}				
}				
}				
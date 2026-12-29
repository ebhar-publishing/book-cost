/**
 * ============================================================================
 * دار إبهار للنشر والتوزيع — استقبال طلبات التسعير
 * صفحة «احسب تكلفة كتابك» (GitHub Pages) ← هذا السكربت ← شيت جوجل + إيميل
 * ============================================================================
 *
 * خطوات التركيب (مرة واحدة، من حساب ebharaward2027@gmail.com):
 *   1. افتح شيت جوجل جديد وسمّه مثلًا «طلبات التسعير».
 *   2. من داخل الشيت: Extensions ← Apps Script.
 *   3. امسح الكود اللي موجود، والصق هذا الملف كله، واحفظ (Ctrl+S).
 *   4. Deploy ← New deployment ← نوعه Web app.
 *        Execute as: Me
 *        Who has access: Anyone
 *      ثم Deploy ووافق على الأذونات.
 *   5. انسخ رابط الـ Web app (بينتهي بـ /exec).
 *   6. افتح index.html في مستودع الصفحة، وحط الرابط في CONFIG.leads.endpoint.
 *
 * بعد كده كل طلب جديد: صف جديد في الشيت + إيميل على OWNER_EMAIL.
 * ============================================================================
 */

// اسم التبويب اللي هتتسجل فيه الطلبات (يتعمل لوحده أول مرة)
var SHEET_NAME = 'leads';

// الإيميل اللي توصله إشعارات الطلبات
var OWNER_EMAIL = 'ebharaward2027@gmail.com';

// أعمدة الشيت بالترتيب
var HEADERS = [
  'التاريخ', 'الاسم', 'التليفون', 'واتساب', 'الدولة', 'العنوان',
  'الخدمة', 'عدد الصفحات', 'الطباعة', 'الصور', 'الإجمالي', 'العملة', 'الصفحة'
];

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error('لا توجد بيانات');
    var d = JSON.parse(e.postData.contents);
    if (!d.name && !d.phone) throw new Error('بيانات ناقصة');

    var sheet = getSheet_();
    sheet.appendRow([
      new Date(),
      d.name || '',
      d.phone || '',
      d.whatsapp || '',
      d.country || '',
      d.address || '',
      d.service || '',
      d.pages || '',
      d.print || '',
      d.images || '',
      d.total || '',
      d.currency || '',
      d.page || ''
    ]);

    MailApp.sendEmail({
      to: OWNER_EMAIL,
      subject: 'طلب تسعير جديد — ' + (d.name || 'بدون اسم') + ' — ' + (d.total || '') + ' ' + (d.currency || ''),
      body: buildBody_(d)
    });

    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

// للتأكد إن النشر شغّال: افتح الرابط في المتصفح، لازم يرجع ok
function doGet() {
  return json_({ ok: true, service: 'ebhar-pricing' });
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.setRightToLeft(true);
    sh.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function buildBody_(d) {
  return [
    'طلب تسعير — دار إبهار للنشر والتوزيع',
    '',
    'الاسم: ' + (d.name || ''),
    'التليفون: ' + (d.phone || ''),
    'واتساب: ' + (d.whatsapp || ''),
    'الدولة: ' + (d.country || ''),
    'العنوان: ' + (d.address || ''),
    '',
    'الخدمة: ' + (d.service || ''),
    'عدد الصفحات: ' + (d.pages || ''),
    'الطباعة: ' + (d.print || ''),
    'الصور: ' + (d.images || ''),
    'الإجمالي التقديري: ' + (d.total || '') + ' ' + (d.currency || ''),
    '',
    'وقت الطلب: ' + (d.ts || new Date().toISOString()),
    'الصفحة: ' + (d.page || '')
  ].join('\n');
}

function json_(o) {
  return ContentService
    .createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}

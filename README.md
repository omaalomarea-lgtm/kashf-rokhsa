# كشف حصر حالة الرخصة المهنية

تطبيق ويب عربي (RTL) لتعبئة كشف حصر حالة الرخصة المهنية لمنسوبي المدرسة، مع حفظ البيانات في جدول Google Sheets وتصديرها إلى Word و PDF.

## الرابط
بعد تفعيل GitHub Pages: `https://omaalomarea-lgtm.github.io/kashf-rokhsa/`

## ربط Google Sheets (مرة واحدة)
1. افتح جدول Google Sheets ← **الإضافات ← Apps Script**.
2. الصق محتوى `apps-script/Code.gs` بدلاً من الكود الموجود، وغيّر قيمة `ACCESS_KEY` إلى رمز دخول تختاره.
3. احفظ، ثم اختر الدالة `setup` واضغط **تشغيل** ووافق على الصلاحيات (تُنشئ ورقتي "بيانات المدرسة" و"المنسوبون" مع ملخص إحصائي).
4. **نشر ← عملية نشر جديدة ← تطبيق ويب**: التنفيذ باسم "أنا"، والوصول "أي شخص". انسخ الرابط المنتهي بـ `/exec`.
5. ضع الرابط في `config.json` ثم `npm install && npm run build` وانسخ `dist/index.html` إلى `index.html` في جذر المستودع.

## التطوير
```bash
npm install
npm run build      # ينتج dist/index.html (ملف واحد مستقل)
npm run test:docx  # يولّد ملف Word تجريبياً للتحقق من البنية
```

- `src/index.html` الواجهة والتنسيقات وقالب الطباعة (A4 أفقي)
- `src/main.js` منطق التطبيق والمزامنة مع Google Sheets
- `src/docxBuilder.js` إنشاء ملف Word (RTL، A4 أفقي، تكرار صف الرأس)
- `apps-script/Code.gs` الخادم الخلفي على Google Apps Script

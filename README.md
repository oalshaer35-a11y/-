# حزمة قوالب Excel الاحترافية — اصنع مرة، بِع مرات

أربعة قوالب Excel جاهزة للبيع، كل قالب بنسختين **عربية (من اليمين لليسار)** و**إنجليزية**،
تعمل بالمعادلات فقط (بدون ماكرو) على Excel 2010+ و Google Sheets و LibreOffice و Excel للجوال.

| القالب | الملف العربي | English file | أهم المميزات |
|---|---|---|---|
| إدارة المخزون | `dist/ar/مخزون.xlsx` | `dist/en/Inventory.xlsx` | 500 صنف · 2000 حركة وارد/صادر · رصيد وقيمة تلقائية · تنبيه إعادة الطلب · لوحة تحكم بالفئات والحركة الشهرية |
| عمولات المندوبين | `dist/ar/عمولات_المندوبين.xlsx` | `dist/en/Sales_Commissions.xlsx` | 30 مندوب · شرائح عمولة متدرجة · المحصّل فقط أو كل المبيعات · مكافأة تحقيق الهدف · ترتيب المندوبين · مصفوفة سنوية لمسير الرواتب |
| تحليل المبيعات | `dist/ar/تحليل_المبيعات.xlsx` | `dist/en/Sales_Analysis.xlsx` | 3000 سطر بيع · ضريبة 15% · ربح وهامش · نمو مقارنة بالسنة السابقة · حسب المنطقة والفئة · أفضل 10 منتجات |
| إدارة المستودعات | `dist/ar/إدارة_المستودعات.xlsx` | `dist/en/Warehouse_Management.xlsx` | 8 مستودعات · مواقع تخزين · استلام/صرف/تحويل/تسوية · رصيد كل صنف في كل مستودع · جرد وفروقات · نسبة الإشغال · تدقيق تلقائي للحركات |

## ما المشترك في كل القوالب
- ورقة **التعليمات** خطوة بخطوة، وورقة **الإعدادات** (اسم الشركة، العملة — الافتراضي ريال سعودي، السنة/الشهر…).
- **الأعمدة الكحلية = إدخال**، **الأعمدة الرمادية ذات العنوان الأخضر = معادلات تلقائية**.
- قوائم منسدلة، تنسيق شرطي (متوفر/إعادة طلب/نفد، نسب التحقيق…)، فلاتر، تجميد العناوين.
- أوراق النتائج ولوحات التحكم محمية (بدون كلمة مرور) حتى لا تُمسح المعادلات بالخطأ.
  لإلغاء الحماية: مراجعة ← إلغاء حماية الورقة.
- بيانات تجريبية واقعية لعرض القالب للمشتري، يمسحها بسهولة (الأعمدة الكحلية فقط).

## إعادة توليد الملفات (للبائع)
الملفات مولّدة بالكامل من كود Python، فأي تعديل (ألوان، اسم علامتك التجارية، أعمدة جديدة) يتم مرة واحدة ثم تعيد البناء:

```bash
pip install openpyxl
python generator/build.py                 # كل القوالب
python generator/build.py inventory       # قالب واحد: inventory | commissions | sales | warehouse
```

الهيكل:
```
generator/
  build.py          نقطة الدخول
  common.py         الأنماط والألوان وأدوات بناء الجداول ولوحات التحكم والرسوم
  i18n.py           أسماء الأوراق المشتركة والإعدادات الافتراضية
  templates/        قالب لكل منتج (inventory, commissions, sales_analysis, warehouse)
dist/ar, dist/en    الملفات الجاهزة للبيع
```

> نصيحة: بعد التوليد افتح الملف في Excel مرة واحدة واحفظه، أو استخدم LibreOffice لإعادة الحساب،
> حتى تظهر القيم فوراً في المعاينات (Google Drive / الجوال). Excel يعيد الحساب تلقائياً عند الفتح.

## أفكار للبيع
- **المنصات:** سلة، زد، Gumroad، Etsy، Payhip، متجر إنستغرام/تيك توك، أو خمسات للخدمات المرتبطة.
- **التسعير المقترح:** القالب الواحد 49–99 ر.س · الحزمة الكاملة 199–249 ر.س · نسخة مخصصة بشعار العميل 300+ ر.س.
- **زيادة القيمة:** فيديو شرح قصير لكل قالب، صور شاشة للوحة التحكم، نسخة مجانية مصغرة كطُعم، خدمة تخصيص مدفوعة.

---

# Professional Excel Template Pack — build once, sell many times

Four ready-to-sell Excel templates, each in **Arabic (RTL)** and **English**, formulas only (no macros),
working in Excel 2010+, Google Sheets, LibreOffice and Excel mobile:

- **Inventory Management** — items, in/out movements, live balance & value, reorder alerts, dashboard.
- **Sales Commissions** — reps & targets, tiered rates, collected-only or all-sales basis, target bonus, ranking, annual payroll matrix.
- **Sales Analysis** — sales log with VAT, profit & margin, year-over-year growth, region/category breakdowns, top-10 products.
- **Warehouse Management** — multiple warehouses, bin locations, receipts/issues/transfers/adjustments, balance per warehouse, stock-count variances, occupancy, automatic transaction checks.

Rebuild with `python generator/build.py`. Default currency is SAR; buyers change it (and company name, year, VAT…) in the **Settings** sheet.

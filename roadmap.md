# EasyConverter - خريطة المشروع

## الهيكل النهائي
```
📁 E-C test
├── E-C.py              ← واجهة المستخدم (GUI)
├── converter.py        ← محرك التحويل
├── pront.txt           ← التعليمات الأصلية
└── roadmap.md          ← هذه الخريطة
```

## المهام (8 خطوات)

### ✅ 1. إنشاء `converter.py` (محرك التحويل)
- فصل منطق التحويل عن الواجهة
- دوال: `pdf_to_text()`, `text_to_docx()`, `docx_to_pdf()`, `pdf_to_docx()`

### ✅ 2. تحسين `convert_to_pdf` - دعم العربية + التنسيق
- استخدام `fpdf2` + `arabic_reshaper` + `python-bidi`
- قراءة تنسيق النص من python-docx (حجم الخط، عريض، مائل، محاذاة)

### ✅ 3. الجداول في PDF
- قراءة جداول python-docx → رسمها في fpdf2

### ✅ 4. الرؤوس والتذييلات وأرقام الصفحات في PDF
- تمديد `FPDF.header()` و `FPDF.footer()`
- قراءة الرؤوس من python-docx sections

### ✅ 5. تحسين `convert_to_word` - حفظ التنسيق
- استخدام `page.get_text("dict")` لاستخراج حجم الخط، bold, italic

### ✅ 6. الجداول من PDF
- استخدام `page.find_tables()` من PyMuPDF
- تحويلها إلى `python-docx.Table`

### ✅ 7. ربط المحرك بالواجهة
- تحديث E-C.py لاستدعاء دوال converter.py

### ✅ 8. ضبط TextCtrl في الواجهة
- إضافة `wx.TE_WORDWRAP` للالتفاف التلقائي
- عنصر SpinCtrl لضبط حجم الخط

## المكتبات المستخدمة
| المكتبة | الاستخدام |
|---------|-----------|
| `wxPython` | واجهة المستخدم |
| `PyMuPDF (fitz)` | قراءة PDF + استخراج النصوص والجداول |
| `python-docx` | قراءة وكتابة ملفات Word |
| `fpdf2` | إنشاء PDF مع دعم تنسيق متقدم |
| `arabic-reshaper` | تشكيل الحروف العربية |
| `python-bidi` | معالجة اتجاه النص RTL |

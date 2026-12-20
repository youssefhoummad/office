# التغييرات في هذه النسخة

نطاق التطبيق: عرض docx وpptx وxlsx فقط، مع إدخال القيم في خانات xlsx. العربية أساسية. الصيغ القديمة doc/ppt/xls غير مدعومة عمداً.

## إصلاحات
- ShareFile: دعم docx (الاسم يبقى .docx بدل .docx.xlsx، ونوع MIME الصحيح للمشاركة).
- MainActivity.onSaveInstanceState: لم تعد بايتات الملف توضع في Bundle (كانت تسبب TransactionTooLargeException).
- PptxReader.unzip: حدّ لعدد الأجزاء وحجم الجزء والمجموع (قنبلة ضغط). ThemePackage.themePart: حدّ 16MB.
- SvgPicture وThemePackage: رفض XML الذي يعلن DTD أو ENTITY (FileGuard.declaresDtdAnyEncoding).
- MainActivity.ownPath: مقارنة المسارات الحقيقية (canonical).
- أسماء الملفات لم تعد تُكتب في logcat.
- .gitignore وNOTICE وbuild.yml كانت نص base64: فُكّ ترميزها.

## حذف
- دوال تنسيق Word/Excel التي لا يستدعيها أحد وخارج النطاق (19 دالة: pickWordFont وpickFill وغيرها).
- أصناف بلا مرجع: BarPreview, ViewInfo, WordFit, docx/WordSheetHolder, xlsx/PhoneView.
- 72 أيقونة tb_* غير مستخدمة، وأنيميشن panel_* وأسلوب AppPanelMotion.

## الجولة الثانية
- **حذف الميزات اليتيمة** (كلها بلا زر يوصل إليها)، عدا الوضع الليلي `toggleDark`: الطباعة (printWord وprintSheet وPrintHtml)، ملء الشاشة، مخطط Word والعلامات والانتقال، تصفية الأعمدة وكشف التكرار، تسمية النسخ ومشاركتها وتصديرها، وما كان يخدمها حصراً (حوالي 60 دالة، مع ColourSwatch وPrintHtml وdocx/WordSheetContent).
- **لم يُحذف المحرر:** DocxEdit وPptxWriter وSheetMove وSelectionEdit وبقية محرك التحرير باقية لخطوة لاحقة.
- **الخيوط:** كل `new Thread` (13 موضعاً) صار `ioPool` واحداً بثلاثة عمال كحد أقصى، يُغلق في onDestroy دون قطع حفظ جارٍ.
- **حقول الخيوط:** readFrom وfreshUri وfreshSize صارت volatile، فالخيط المحمِّل يكتبها والشاشة تقرؤها.
- **الذاكرة:** readAll يسأل عن الحجم أولاً ويقرأ في مصفوفة بحجمه تماماً (كان الذروة نحو ثلاثة أضعاف الملف). android:largeHeap=true في المانيفست. ذاكرة الصور المؤقتة في SlideView صارت محدودة في الموضعين.
- رسالة فشل الفتح لم تعد تقول «xlsx» وحدها.

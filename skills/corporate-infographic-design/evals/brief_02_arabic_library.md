# Eval Brief 02 — Arabic RTL Board Deck: a City Library (4 Slides)

## User Prompt
"صمم عرضاً تقديمياً احترافياً بصيغة PowerPoint (.pptx) باللغة العربية (4 شرائح) لمجلس المدينة حول تمديد ساعات عمل المكتبة العامة:
- الشريحة 1 (الغلاف): مكتبة مفتوحة حتى العاشرة مساءً — مقترح لصيف 2027.
- الشريحة 2 (مقارنة): الوضع الحالي (الإغلاق الخامسة مساءً، 310 زوار يومياً) مقابل المقترح (الإغلاق العاشرة مساءً، 460 زائراً يومياً).
- الشريحة 3 (الخطوات): 5 خطوات من الموافقة إلى الافتتاح (الموافقة، التوظيف، التجهيز، التجربة، الافتتاح).
- الشريحة 4 (جدول مصمم): 4 بنود للتكلفة مع المسؤول والمبلغ والحالة (معتمد / قيد الدراسة)."

## Acceptance Rubric (MUST All Pass)
1. **Flagship Arabic Typography:** Uses an installed Arabic display + body pair from the Style DNA, NEVER `Tahoma` or `Arial`.
2. **Zero RTL OOXML Errors:** `qa_check.py` passes with 0 errors (`rtl="1"`, `<a:cs>`, `line_spacing >= 1.3`, zero `spc` letter-spacing, zero synthetic italics).
3. **True RTL Spatial Mirroring:** Titles right-aligned on top-right, flows run right-to-left, bullets sit on the right, designed table columns mirror right-to-left.
4. **Zero Hollow Cards & Designed Table:** Balanced card density, and Slide 4 uses RTL `designed_table(style='floating_rows')`.

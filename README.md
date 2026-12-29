<div dir="rtl">

# مهارة تقارير رفاق

مهارة للمساعدات الذكية (بصيغة [Agent Skills](https://agentskills.io) المفتوحة) تحوّل بيانات الموظف إلى تقرير بهوية جمعية رفاق 2026: ملف Word على الورق الرسمي، أو عرض PowerPoint بالغلاف المعتمد، ومعهما PDF.

## الاستخدام
بعد إضافة المهارة، يكتب الموظف طلبه بأسلوبه، مثل:

> جهّز تقريري الشهري لشهر نوفمبر، وهذه ملاحظاتي: ...

أو يطلب «أرسل لي نموذج التقرير الشهري» ثم يعبّيه.

الأنواع: شهري، برنامج أو فعالية، أداء ومؤشرات، عام.

## الإضافة
1. ضع ملفات خط فاطمة المرخصة في `refaq-reports/assets/fonts` (الأسماء في الملف الموجود داخل المجلد).
2. من جذر المستودع: `python package.py`، فيخرج الملف `refaq-reports.skill`.
3. ارفعه من صفحة المهارات في المنصة. الملف بصيغة ZIP، فإن طلبت المنصة امتداد `.zip` فغيّر الامتداد.

وثبّت الخطوط على أجهزة الموظفين الذين سيعدّلون ملفات Word وPowerPoint. ملفات PDF لا تحتاج ذلك.

## التشغيل بدون مساعد ذكي
</div>

```bash
pip install -r refaq-reports/requirements.txt
python refaq-reports/scripts/build_report.py refaq-reports/examples/monthly.json --out out --layout both
python tests/test_reports.py
```

<div dir="rtl">

إنشاء PDF يحتاج LibreOffice.

## قبل النشر
- **اجعل المستودع خاصًا (Private).** فيه شعار الجمعية وورقها الرسمي وشعارات جهات أخرى.
- خط فاطمة تجاري، و`.gitignore` يمنع رفعه.
- لا ترفع تقارير حقيقية أو بيانات مستفيدين. الأمثلة هنا وهمية بالكامل.

## التعديل
| تريد تغيير | الملف |
|---|---|
| أسلوب الكتابة والخطوات | `refaq-reports/SKILL.md` |
| أسئلة النماذج | `refaq-reports/references/intake-forms.md` |
| الورق الرسمي أو الغلاف أو الشعار | `refaq-reports/assets/brand` بنفس الأسماء والأبعاد |
| الألوان | أول `refaq-reports/scripts/common.py` |

## الحقوق
الهوية والشعار: جميع الحقوق محفوظة لجمعية رفاق. الخطان Montserrat وNoto Naskh Arabic برخصة OFL المرفقة معهما.

</div>

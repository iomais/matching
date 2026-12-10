# clarity

برنامج الحسابات — بديل بايثون لملف `حسابات.xlsx`. البرنامج ملف واحد بيشتغل محليًا،
وبيفتح واجهته في المتصفح، وبيحفظ البيانات في `hesabat_data.json` مع نسخة احتياطية يومية
في فولدر `backups`.

## التشغيل

```
python hesabat_.py
```

- `python hesabat_.py --report` يطبع الملخص في الشاشة.
- `python hesabat_.py --import-xlsx حسابات.xlsx` يستورد من ملف Excel.
- `python hesabat_.py --export-xlsx out.xlsx` يصدّر تقرير Excel.

المطلوب بايثون 3.8 أو أحدث. مكتبة `openpyxl` مطلوبة بس لو هتستورد أو تصدّر Excel:

```
pip install openpyxl
```

## اللي جوه المجلد

- `الحسابات/hesabat_.py`: البرنامج كله (الخادم المحلي والواجهة والمنطق).
- `الحسابات/hesabat_data.json`: البيانات الحالية.
- `الحسابات/backups/`: نسخ يومية من البيانات.
- `الحسابات/hesabat_backup_2026-12-08.json` و `hesabat_before_replace.json`: نسخ قديمة محفوظة.

## ملاحظة

البيانات كلها في ملف JSON واحد، فأي تعديل في البرنامج يفضل يتجرب على نسخة من الملف الأول.

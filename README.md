# مكتبة pyexcel_xls للغة APL

مكتبة pyexcel_xls للغة APL. كلمات عربية للغة APL تلف حزمة Python الحقيقية `pyexcel_xls`.

## التثبيت

```
عمار مكتبة تحميل pyexcel_xls
```

أو من داخل مشروعك:

```apl
استورد pyexcel_xls
```

## الاستخدام

المكتبة بتلف حزمة Python اسمها `pyexcel_xls`، فلازم تكون متسطبة:

```
pip install pyexcel-xls
```

## الكلمات اللي بتضيفها

**32 عنصراً عربياً** (الدوال: 25، الثوابت: 7).

| الكلمة | تقابل في Python | النوع |
|---|---|---|
| `بيكسيل_كسلس_جلب_بيانات` | `pyexcel_xls.get_data` | دالة |
| `بيكسيل_كسلس_ساف_بيانات` | `pyexcel_xls.save_data` | دالة |
| `بيكسيل_كسلس_كسلرد_فيرسيون_2_ور_جريتير` | `pyexcel_xls.xlrd_version_2_or_greater` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ريدير` | `pyexcel_xls.xlsr.XLSReader` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ريدير_أغلق` | `pyexcel_xls.xlsr.XLSReader.close` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ريدير_اقرأ_شيت` | `pyexcel_xls.xlsr.XLSReader.read_sheet` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ريدير_جلب_كسلس_بوك` | `pyexcel_xls.xlsr.XLSReader.get_xls_book` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ين_كونتينت` | `pyexcel_xls.xlsr.XLSInContent` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ين_ملف` | `pyexcel_xls.xlsr.XLSInFile` | دالة |
| `بيكسيل_كسلس_كسلسر_XLS_ين_ميموري` | `pyexcel_xls.xlsr.XLSInMemory` | دالة |
| `بيكسيل_كسلس_كسلسر_XL_شيت` | `pyexcel_xls.xlsr.XLSheet` | دالة |
| `بيكسيل_كسلس_كسلسر_XL_شيت_رو_مكرر` | `pyexcel_xls.xlsr.XLSheet.row_iterator` | دالة |
| `بيكسيل_كسلس_كسلسر_XL_شيت_سيل_قيمة` | `pyexcel_xls.xlsr.XLSheet.cell_value` | دالة |
| `بيكسيل_كسلس_كسلسر_XL_شيت_كولومن_مكرر` | `pyexcel_xls.xlsr.XLSheet.column_iterator` | دالة |
| `بيكسيل_كسلس_كسلسر_كالكولات_وفسيتس` | `pyexcel_xls.xlsr.calculate_offsets` | دالة |
| `بيكسيل_كسلس_كسلسر_كسلدات_إلى_بيثون_تاريخ` | `pyexcel_xls.xlsr.xldate_to_python_date` | دالة |
| `بيكسيل_كسلس_كسلسر_ميرجيد_سيل` | `pyexcel_xls.xlsr.MergedCell` | دالة |
| `بيكسيل_كسلس_كسلسر_ميرجيد_سيل_ريجيستير_سيلس` | `pyexcel_xls.xlsr.MergedCell.register_cells` | دالة |
| `بيكسيل_كسلس_كسلسو_XLS_وريتير` | `pyexcel_xls.xlsw.XLSWriter` | دالة |
| `بيكسيل_كسلس_كسلسو_XLS_وريتير_أغلق` | `pyexcel_xls.xlsw.XLSWriter.close` | دالة |
| `بيكسيل_كسلس_كسلسو_XLS_وريتير_إنشاء_شيت` | `pyexcel_xls.xlsw.XLSWriter.create_sheet` | دالة |
| `بيكسيل_كسلس_كسلسو_XLS_وريتير_اكتب` | `pyexcel_xls.xlsw.XLSWriter.write` | دالة |
| `بيكسيل_كسلس_كسلسو_XL_شيت_وريتير` | `pyexcel_xls.xlsw.XLSheetWriter` | دالة |
| `بيكسيل_كسلس_كسلسو_XL_شيت_وريتير_أغلق` | `pyexcel_xls.xlsw.XLSheetWriter.close` | دالة |
| `بيكسيل_كسلس_كسلسو_XL_شيت_وريتير_اكتب_رو` | `pyexcel_xls.xlsw.XLSheetWriter.write_row` | دالة |
| `بيكسيل_كسلس_XLRD_فيرسيون_2_OR_ABOVE` | `pyexcel_xls.XLRD_VERSION_2_OR_ABOVE` | ثابت |
| `بيكسيل_كسلس_كسلسر_افتراضي_ERROR_VALUE` | `pyexcel_xls.xlsr.DEFAULT_ERROR_VALUE` | ثابت |
| `بيكسيل_كسلس_كسلسو_EMPTY_SHEET_NOT_الويد` | `pyexcel_xls.xlsw.EMPTY_SHEET_NOT_ALLOWED` | ثابت |
| `بيكسيل_كسلس_كسلسو_افتراضي_DATE_فورمات` | `pyexcel_xls.xlsw.DEFAULT_DATE_FORMAT` | ثابت |
| `بيكسيل_كسلس_كسلسو_افتراضي_TIME_فورمات` | `pyexcel_xls.xlsw.DEFAULT_TIME_FORMAT` | ثابت |
| `بيكسيل_كسلس_كسلسو_افتراضي_تاريخ_ووقت_فورمات` | `pyexcel_xls.xlsw.DEFAULT_DATETIME_FORMAT` | ثابت |
| `بيكسيل_كسلس_كسلسو_افتراضي_لونجتيم_فورمات` | `pyexcel_xls.xlsw.DEFAULT_LONGTIME_FORMAT` | ثابت |

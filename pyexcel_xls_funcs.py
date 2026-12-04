"""مولّد تلقائياً — مكتبة pyexcel_xls لـ APL.

مكتبة pyexcel_xls للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية pyexcel_xls، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

PYEXCEL_XLS_FUNCS = {
    "بيكسيل_كسلس_جلب_بيانات": "pyexcel_xls.get_data",
    "بيكسيل_كسلس_ساف_بيانات": "pyexcel_xls.save_data",
    "بيكسيل_كسلس_كسلرد_فيرسيون_2_ور_جريتير": "pyexcel_xls.xlrd_version_2_or_greater",
    "بيكسيل_كسلس_كسلسر_XLS_ريدير": "pyexcel_xls.xlsr.XLSReader",
    "بيكسيل_كسلس_كسلسر_XLS_ريدير_أغلق": "pyexcel_xls.xlsr.XLSReader.close",
    "بيكسيل_كسلس_كسلسر_XLS_ريدير_اقرأ_شيت": "pyexcel_xls.xlsr.XLSReader.read_sheet",
    "بيكسيل_كسلس_كسلسر_XLS_ريدير_جلب_كسلس_بوك": "pyexcel_xls.xlsr.XLSReader.get_xls_book",
    "بيكسيل_كسلس_كسلسر_XLS_ين_كونتينت": "pyexcel_xls.xlsr.XLSInContent",
    "بيكسيل_كسلس_كسلسر_XLS_ين_ملف": "pyexcel_xls.xlsr.XLSInFile",
    "بيكسيل_كسلس_كسلسر_XLS_ين_ميموري": "pyexcel_xls.xlsr.XLSInMemory",
    "بيكسيل_كسلس_كسلسر_XL_شيت": "pyexcel_xls.xlsr.XLSheet",
    "بيكسيل_كسلس_كسلسر_XL_شيت_رو_مكرر": "pyexcel_xls.xlsr.XLSheet.row_iterator",
    "بيكسيل_كسلس_كسلسر_XL_شيت_سيل_قيمة": "pyexcel_xls.xlsr.XLSheet.cell_value",
    "بيكسيل_كسلس_كسلسر_XL_شيت_كولومن_مكرر": "pyexcel_xls.xlsr.XLSheet.column_iterator",
    "بيكسيل_كسلس_كسلسر_كالكولات_وفسيتس": "pyexcel_xls.xlsr.calculate_offsets",
    "بيكسيل_كسلس_كسلسر_كسلدات_إلى_بيثون_تاريخ": "pyexcel_xls.xlsr.xldate_to_python_date",
    "بيكسيل_كسلس_كسلسر_ميرجيد_سيل": "pyexcel_xls.xlsr.MergedCell",
    "بيكسيل_كسلس_كسلسر_ميرجيد_سيل_ريجيستير_سيلس": "pyexcel_xls.xlsr.MergedCell.register_cells",
    "بيكسيل_كسلس_كسلسو_XLS_وريتير": "pyexcel_xls.xlsw.XLSWriter",
    "بيكسيل_كسلس_كسلسو_XLS_وريتير_أغلق": "pyexcel_xls.xlsw.XLSWriter.close",
    "بيكسيل_كسلس_كسلسو_XLS_وريتير_إنشاء_شيت": "pyexcel_xls.xlsw.XLSWriter.create_sheet",
    "بيكسيل_كسلس_كسلسو_XLS_وريتير_اكتب": "pyexcel_xls.xlsw.XLSWriter.write",
    "بيكسيل_كسلس_كسلسو_XL_شيت_وريتير": "pyexcel_xls.xlsw.XLSheetWriter",
    "بيكسيل_كسلس_كسلسو_XL_شيت_وريتير_أغلق": "pyexcel_xls.xlsw.XLSheetWriter.close",
    "بيكسيل_كسلس_كسلسو_XL_شيت_وريتير_اكتب_رو": "pyexcel_xls.xlsw.XLSheetWriter.write_row",
}

PYEXCEL_XLS_CONSTS = {
    "بيكسيل_كسلس_XLRD_فيرسيون_2_OR_ABOVE": "pyexcel_xls.XLRD_VERSION_2_OR_ABOVE",
    "بيكسيل_كسلس_كسلسر_افتراضي_ERROR_VALUE": "pyexcel_xls.xlsr.DEFAULT_ERROR_VALUE",
    "بيكسيل_كسلس_كسلسو_EMPTY_SHEET_NOT_الويد": "pyexcel_xls.xlsw.EMPTY_SHEET_NOT_ALLOWED",
    "بيكسيل_كسلس_كسلسو_افتراضي_DATE_فورمات": "pyexcel_xls.xlsw.DEFAULT_DATE_FORMAT",
    "بيكسيل_كسلس_كسلسو_افتراضي_TIME_فورمات": "pyexcel_xls.xlsw.DEFAULT_TIME_FORMAT",
    "بيكسيل_كسلس_كسلسو_افتراضي_تاريخ_ووقت_فورمات": "pyexcel_xls.xlsw.DEFAULT_DATETIME_FORMAT",
    "بيكسيل_كسلس_كسلسو_افتراضي_لونجتيم_فورمات": "pyexcel_xls.xlsw.DEFAULT_LONGTIME_FORMAT",
}

IMPORT_MODULES = ['pyexcel_xls', 'pyexcel_xls.xlsr', 'pyexcel_xls.xlsw']
IMPORT_CHECK = r"(?<![\w.])(?:pyexcel_xls)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

PYEXCEL_XLS_HELP = [
    "# pyexcel_xls - مكتبة pyexcel_xls للغة APL",
]

_PYEXCEL_XLS_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _pyexcel_xls_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in PYEXCEL_XLS_CONSTS:
        return PYEXCEL_XLS_CONSTS[word]
    if word in PYEXCEL_XLS_FUNCS:
        return PYEXCEL_XLS_FUNCS[word] + (open_paren or "")
    return match.group(0)


def PYEXCEL_XLS_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _PYEXCEL_XLS_TOKEN.sub(_pyexcel_xls_replace, text)

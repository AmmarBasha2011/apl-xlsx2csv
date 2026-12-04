"""مولّد تلقائياً — مكتبة xlsx2csv لـ APL.

مكتبة xlsx2csv للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية xlsx2csv، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

XLSX2CSV_FUNCS = {
    "كسلسكس_2_كسف_اوت_ملف_الريدي_يكسيستس_استثناء": "xlsx2csv.OutFileAlreadyExistsException",
    "كسلسكس_2_كسف_ريلاتيونشيبس": "xlsx2csv.Relationships",
    "كسلسكس_2_كسف_ريلاتيونشيبس_بارس": "xlsx2csv.Relationships.parse",
    "كسلسكس_2_كسف_ستريب_فورمات_ليتيرالس": "xlsx2csv.strip_format_literals",
    "كسلسكس_2_كسف_ستيليس": "xlsx2csv.Styles",
    "كسلسكس_2_كسف_ستيليس_بارس": "xlsx2csv.Styles.parse",
    "كسلسكس_2_كسف_ستيليس_تشك_يكسيستس": "xlsx2csv.Styles.chk_exists",
    "كسلسكس_2_كسف_شاريد_سترينجس": "xlsx2csv.SharedStrings",
    "كسلسكس_2_كسف_شاريد_سترينجس_بارس": "xlsx2csv.SharedStrings.parse",
    "كسلسكس_2_كسف_شاريد_سترينجس_ريبلاك_سطر_بريكس": "xlsx2csv.SharedStrings.replace_line_breaks",
    "كسلسكس_2_كسف_شاريد_سترينجس_هاندل_بدء_يليمينت": "xlsx2csv.SharedStrings.handleStartElement",
    "كسلسكس_2_كسف_شاريد_سترينجس_هاندل_حرف_بيانات": "xlsx2csv.SharedStrings.handleCharData",
    "كسلسكس_2_كسف_شاريد_سترينجس_هاندل_نهاية_يليمينت": "xlsx2csv.SharedStrings.handleEndElement",
    "كسلسكس_2_كسف_شاريد_سترينجس_يسكاب_سترينجس": "xlsx2csv.SharedStrings.escape_strings",
    "كسلسكس_2_كسف_شيت": "xlsx2csv.Sheet",
    "كسلسكس_2_كسف_شيت_أغلق": "xlsx2csv.Sheet.close",
    "كسلسكس_2_كسف_شيت_إلى_كسف": "xlsx2csv.Sheet.to_csv",
    "كسلسكس_2_كسف_شيت_ضبط_تضمين_هيبيرلينكس": "xlsx2csv.Sheet.set_include_hyperlinks",
    "كسلسكس_2_كسف_شيت_ضبط_تيميفورمات": "xlsx2csv.Sheet.set_timeformat",
    "كسلسكس_2_كسف_شيت_ضبط_داتيفورمات": "xlsx2csv.Sheet.set_dateformat",
    "كسلسكس_2_كسف_شيت_ضبط_سكيب_تريلينج_كولومنس": "xlsx2csv.Sheet.set_skip_trailing_columns",
    "كسلسكس_2_كسف_شيت_ضبط_سكيب_هيدين_روس": "xlsx2csv.Sheet.set_skip_hidden_rows",
    "كسلسكس_2_كسف_شيت_ضبط_سكيب_يمبتي_أسطر": "xlsx2csv.Sheet.set_skip_empty_lines",
    "كسلسكس_2_كسف_شيت_ضبط_سيفلوت": "xlsx2csv.Sheet.set_scifloat",
    "كسلسكس_2_كسف_شيت_ضبط_فلوتفورمات": "xlsx2csv.Sheet.set_floatformat",
    "كسلسكس_2_كسف_شيت_ضبط_ميرج_سيلس": "xlsx2csv.Sheet.set_merge_cells",
    "كسلسكس_2_كسف_شيت_ضبط_نو_سطر_بريكس": "xlsx2csv.Sheet.set_no_line_breaks",
    "كسلسكس_2_كسف_شيت_ضبط_يجنور_بيرسينتاج": "xlsx2csv.Sheet.set_ignore_percentage",
    "كسلسكس_2_كسف_شيت_ضبط_يجنور_فورماتس": "xlsx2csv.Sheet.set_ignore_formats",
    "كسلسكس_2_كسف_شيت_نوت_فاوند_استثناء": "xlsx2csv.SheetNotFoundException",
    "كسلسكس_2_كسف_شيت_هاندل_بدء_يليمينت": "xlsx2csv.Sheet.handleStartElement",
    "كسلسكس_2_كسف_شيت_هاندل_حرف_بيانات": "xlsx2csv.Sheet.handleCharData",
    "كسلسكس_2_كسف_شيت_هاندل_نهاية_يليمينت": "xlsx2csv.Sheet.handleEndElement",
    "كسلسكس_2_كسف_كسلسكس_2_كسف": "xlsx2csv.Xlsx2csv",
    "كسلسكس_2_كسف_كسلسكس_2_كسف_أغلق": "xlsx2csv.Xlsx2csv.close",
    "كسلسكس_2_كسف_كسلسكس_2_كسف_جلب_شيت_يد_حسب_اسم": "xlsx2csv.Xlsx2csv.getSheetIdByName",
    "كسلسكس_2_كسف_كسلسكس_2_كسف_كونفيرت": "xlsx2csv.Xlsx2csv.convert",
    "كسلسكس_2_كسف_كسلسكس_استثناء": "xlsx2csv.XlsxException",
    "كسلسكس_2_كسف_كسلسكس_قيمة_خطأ": "xlsx2csv.XlsxValueError",
    "كسلسكس_2_كسف_كونتينت_أنواع": "xlsx2csv.ContentTypes",
    "كسلسكس_2_كسف_كونتينت_أنواع_بارس": "xlsx2csv.ContentTypes.parse",
    "كسلسكس_2_كسف_كونفيرت_ريكورسيف": "xlsx2csv.convert_recursive",
    "كسلسكس_2_كسف_مين": "xlsx2csv.main",
    "كسلسكس_2_كسف_وركبوك": "xlsx2csv.Workbook",
    "كسلسكس_2_كسف_وركبوك_بارس": "xlsx2csv.Workbook.parse",
    "كسلسكس_2_كسف_ينفاليد_كسلسكس_ملف_استثناء": "xlsx2csv.InvalidXlsxFileException",
}

XLSX2CSV_CONSTS = {
    "كسلسكس_2_كسف_ROUND_HALF_UP": "xlsx2csv.ROUND_HALF_UP",
    "كسلسكس_2_كسف_افتراضي_APP_PATH": "xlsx2csv.DEFAULT_APP_PATH",
    "كسلسكس_2_كسف_افتراضي_وركبوك_PATH": "xlsx2csv.DEFAULT_WORKBOOK_PATH",
    "كسلسكس_2_كسف_كسملبارسير_نوافذ_نيولين_STR": "xlsx2csv.XMLPARSER_WINDOWS_NEWLINE_STR",
}

IMPORT_MODULES = ['xlsx2csv']
IMPORT_CHECK = r"(?<![\w.])(?:xlsx2csv)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

XLSX2CSV_HELP = [
    "# xlsx2csv - مكتبة xlsx2csv للغة APL",
]

_XLSX2CSV_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _xlsx2csv_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in XLSX2CSV_CONSTS:
        return XLSX2CSV_CONSTS[word]
    if word in XLSX2CSV_FUNCS:
        return XLSX2CSV_FUNCS[word] + (open_paren or "")
    return match.group(0)


def XLSX2CSV_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _XLSX2CSV_TOKEN.sub(_xlsx2csv_replace, text)

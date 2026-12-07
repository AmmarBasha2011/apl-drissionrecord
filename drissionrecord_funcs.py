"""مولّد تلقائياً — مكتبة drissionrecord لـ APL.

مكتبة DrissionRecord للغة APL.

كل الأسماء وُلّدت آلياً من معرّفات الحزمة الحقيقية DrissionRecord، وتُرجم كل اسم إلى مسار
Python كامل. كل عنصر يشير إلى كائن Python حقيقي في الحزمة.
"""

import re

DRISSIONRECORD_FUNCS = {
    "دريسيون_ريكورد_بيانات_رو_بيانات": "DrissionRecord.data.RowData",
    "دريسيون_ريكورد_بيانات_رو_بيانات_كورد": "DrissionRecord.data.RowData.coord",
    "دريسيون_ريكورد_بيانات_رو_بيانات_كول": "DrissionRecord.data.RowData.col",
    "دريسيون_ريكورد_بيانات_رو_صحيح": "DrissionRecord.data.RowInt",
    "دريسيون_ريكورد_بيانات_رو_عشري": "DrissionRecord.data.RowFloat",
    "دريسيون_ريكورد_بيانات_رو_قائمة": "DrissionRecord.data.RowList",
    "دريسيون_ريكورد_بيانات_رو_قاموس": "DrissionRecord.data.RowDict",
    "دريسيون_ريكورد_بيانات_رو_لاشيء": "DrissionRecord.data.RowNone",
    "دريسيون_ريكورد_بيانات_رو_نص": "DrissionRecord.data.RowStr",
    "دريسيون_ريكورد_تولس_أضف_يسار_يمين": "DrissionRecord.tools.add_left_right",
    "دريسيون_ريكورد_تولس_احذف_نهاية_نونيس": "DrissionRecord.tools.remove_end_Nones",
    "دريسيون_ريكورد_تولس_بروسيس_كونتينت_جسون": "DrissionRecord.tools.process_content_json",
    "دريسيون_ريكورد_تولس_بروسيس_كونتينت_كسلسكس": "DrissionRecord.tools.process_content_xlsx",
    "دريسيون_ريكورد_تولس_بروسيس_نوثينج": "DrissionRecord.tools.process_nothing",
    "دريسيون_ريكورد_تولس_بيانات_2_نص": "DrissionRecord.tools.data2str",
    "دريسيون_ريكورد_تولس_جلب_أول_قاموس_كسف": "DrissionRecord.tools.get_first_dict_csv",
    "دريسيون_ريكورد_تولس_جلب_أول_قاموس_كسلسكس": "DrissionRecord.tools.get_first_dict_xlsx",
    "دريسيون_ريكورد_تولس_جلب_ريل_رو": "DrissionRecord.tools.get_real_row",
    "دريسيون_ريكورد_تولس_جلب_لونج": "DrissionRecord.tools.get_long",
    "دريسيون_ريكورد_تولس_جلب_مفتاح_كولس": "DrissionRecord.tools.get_key_cols",
    "دريسيون_ريكورد_تولس_جلب_وسابل_مسار": "DrissionRecord.tools.get_usable_path",
    "دريسيون_ريكورد_تولس_دو_نوثينج": "DrissionRecord.tools.do_nothing",
    "دريسيون_ريكورد_تولس_ماك_فاليد_اسم": "DrissionRecord.tools.make_valid_name",
    "دريسيون_ريكورد_تولس_نو_يسار_يمين": "DrissionRecord.tools.no_left_right",
    "دريسيون_ريكورد_تولس_هل_1D_بيانات": "DrissionRecord.tools.is_1D_data",
    "دريسيون_ريكورد_تولس_هل_سينجل_بيانات": "DrissionRecord.tools.is_single_data",
    "دريسيون_ريكورد_ريكوردير_ريكوردير": "DrissionRecord.recorder.Recorder",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_أضف_بيانات": "DrissionRecord.recorder.Recorder.add_data",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_أضف_روس_هيغت": "DrissionRecord.recorder.Recorder.add_rows_height",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_أضف_ستيليس": "DrissionRecord.recorder.Recorder.add_styles",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_أضف_كولس_ويدث": "DrissionRecord.recorder.Recorder.add_cols_width",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_أضف_لينك": "DrissionRecord.recorder.Recorder.add_link",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_أضف_يمج": "DrissionRecord.recorder.Recorder.add_img",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_احذف": "DrissionRecord.recorder.Recorder.delete",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_باكوب": "DrissionRecord.recorder.Recorder.backup",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_روس": "DrissionRecord.recorder.Recorder.rows",
    "دريسيون_ريكورد_ريكوردير_ريكوردير_ريكورد": "DrissionRecord.recorder.Recorder.record",
    "دريسيون_ريكورد_سيتير_سيتير": "DrissionRecord.setter.Setter",
    "دريسيون_ريكورد_سيتير_سيتير_اوتو_باكوب": "DrissionRecord.setter.Setter.auto_backup",
    "دريسيون_ريكورد_سيتير_سيتير_ذاكرة_مؤقتة_حجم": "DrissionRecord.setter.Setter.cache_size",
    "دريسيون_ريكورد_سيتير_سيتير_شو_مسج": "DrissionRecord.setter.Setter.show_msg",
    "دريسيون_ريكورد_سيتير_سيتير_مسار": "DrissionRecord.setter.Setter.path",
    "دريسيون_ريكورد_سيتير_سيتير_ملف_نوع": "DrissionRecord.setter.Setter.file_type",
    "دريسيون_ريكورد_سيل_ستيل": "DrissionRecord.CellStyle",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير": "DrissionRecord.handlers.base_handler.BaseHandler",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف": "DrissionRecord.handlers.base_handler.BaseHandler.add",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف_بيانات": "DrissionRecord.handlers.base_handler.BaseHandler.add_data",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف_روس_هيغت": "DrissionRecord.handlers.base_handler.BaseHandler.add_rows_height",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف_ستيليس": "DrissionRecord.handlers.base_handler.BaseHandler.add_styles",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف_كولس_ويدث": "DrissionRecord.handlers.base_handler.BaseHandler.add_cols_width",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف_لينك": "DrissionRecord.handlers.base_handler.BaseHandler.add_link",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_أضف_يمج": "DrissionRecord.handlers.base_handler.BaseHandler.add_img",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_امسح": "DrissionRecord.handlers.base_handler.BaseHandler.clear",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_روس": "DrissionRecord.handlers.base_handler.BaseHandler.rows",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_أساس_هاندلير_ريكورد": "DrissionRecord.handlers.base_handler.BaseHandler.record",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_بارس_كورد": "DrissionRecord.handlers.base_handler.parse_coord",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_شيت_ليك_هاندلير": "DrissionRecord.handlers.base_handler.SheetLikeHandler",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_شيت_ليك_هاندلير_ضبط_اوتو_جديد_هيدير": "DrissionRecord.handlers.base_handler.SheetLikeHandler.set_auto_new_header",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_نص_ليك_هاندلير": "DrissionRecord.handlers.base_handler.TextLikeHandler",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_نص_ليك_هاندلير_أضف_بيانات": "DrissionRecord.handlers.base_handler.TextLikeHandler.add_data",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_نص_ليك_هاندلير_ريكورد": "DrissionRecord.handlers.base_handler.TextLikeHandler.record",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_نص_ليك_هاندلير_ضبط_ينكودينج": "DrissionRecord.handlers.base_handler.TextLikeHandler.set_encoding",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_يملك_يسار_يمين": "DrissionRecord.handlers.base_handler.HasLeftRight",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_يملك_يسار_يمين_ضبط_يسار": "DrissionRecord.handlers.base_handler.HasLeftRight.set_left",
    "دريسيون_ريكورد_هاندليرس_أساس_هاندلير_يملك_يسار_يمين_ضبط_يمين": "DrissionRecord.handlers.base_handler.HasLeftRight.set_right",
    "دريسيون_ريكورد_هاندليرس_بيت_هاندلير_بيت_هاندلير": "DrissionRecord.handlers.byte_handler.ByteHandler",
    "دريسيون_ريكورد_هاندليرس_بيت_هاندلير_بيت_هاندلير_أضف_بيانات": "DrissionRecord.handlers.byte_handler.ByteHandler.add_data",
    "دريسيون_ريكورد_هاندليرس_بيت_هاندلير_بيت_هاندلير_امسح": "DrissionRecord.handlers.byte_handler.ByteHandler.clear",
    "دريسيون_ريكورد_هاندليرس_بيت_هاندلير_بيت_هاندلير_ريكورد": "DrissionRecord.handlers.byte_handler.ByteHandler.record",
    "دريسيون_ريكورد_هاندليرس_تكست_هاندلير_TXT_هاندلير": "DrissionRecord.handlers.txt_handler.TXTHandler",
    "دريسيون_ريكورد_هاندليرس_تكست_هاندلير_TXT_هاندلير_روس": "DrissionRecord.handlers.txt_handler.TXTHandler.rows",
    "دريسيون_ريكورد_هاندليرس_تكست_هاندلير_سلو_بيانات_2_قائمة": "DrissionRecord.handlers.txt_handler.slowData2list",
    "دريسيون_ريكورد_هاندليرس_جسون_هاندلير_JSON_هاندلير": "DrissionRecord.handlers.json_handler.JSONHandler",
    "دريسيون_ريكورد_هاندليرس_جسون_هاندلير_JSON_هاندلير_أضف_بيانات": "DrissionRecord.handlers.json_handler.JSONHandler.add_data",
    "دريسيون_ريكورد_هاندليرس_جسون_هاندلير_JSON_هاندلير_امسح": "DrissionRecord.handlers.json_handler.JSONHandler.clear",
    "دريسيون_ريكورد_هاندليرس_جسون_هاندلير_JSON_هاندلير_روس": "DrissionRecord.handlers.json_handler.JSONHandler.rows",
    "دريسيون_ريكورد_هاندليرس_جسون_هاندلير_JSON_هاندلير_ريكورد": "DrissionRecord.handlers.json_handler.JSONHandler.record",
    "دريسيون_ريكورد_هاندليرس_جسون_هاندلير_ناف": "DrissionRecord.handlers.json_handler.nav",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_JSONL_هاندلير": "DrissionRecord.handlers.jsonl_handler.JSONLHandler",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_JSONL_هاندلير_روس": "DrissionRecord.handlers.jsonl_handler.JSONLHandler.rows",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_بيانات_2_بيانات_ويث_رو": "DrissionRecord.handlers.jsonl_handler.data2DataWithRow",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_جلب_جسونل_رو_مفتاح_نوت_صحيح": "DrissionRecord.handlers.jsonl_handler.get_jsonl_row_key_not_True",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_جلب_جسونل_رو_مفتاح_هل_صحيح": "DrissionRecord.handlers.jsonl_handler.get_jsonl_row_key_is_True",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_جلب_جسونل_روس": "DrissionRecord.handlers.jsonl_handler.get_jsonl_rows",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_جلب_جسونل_روس_ويث_عدد": "DrissionRecord.handlers.jsonl_handler.get_jsonl_rows_with_count",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_هاندل_تكست_أسطر": "DrissionRecord.handlers.jsonl_handler.handle_txt_lines",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_هاندل_جسونل_بيانات": "DrissionRecord.handlers.jsonl_handler.handle_jsonl_data",
    "دريسيون_ريكورد_هاندليرس_جسونل_هاندلير_هاندل_سطر_جسونل": "DrissionRecord.handlers.jsonl_handler.handle_line_jsonl",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير": "DrissionRecord.handlers.db_handler.DBHandler",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير_أضف_بيانات": "DrissionRecord.handlers.db_handler.DBHandler.add_data",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير_امسح": "DrissionRecord.handlers.db_handler.DBHandler.clear",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير_روس": "DrissionRecord.handlers.db_handler.DBHandler.rows",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير_ريكورد": "DrissionRecord.handlers.db_handler.DBHandler.record",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير_شغّل_سقل": "DrissionRecord.handlers.db_handler.DBHandler.run_sql",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_DB_هاندلير_ضبط_تابل": "DrissionRecord.handlers.db_handler.DBHandler.set_table",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_أضف_دب_كول": "DrissionRecord.handlers.db_handler.add_db_col",
    "دريسيون_ريكورد_هاندليرس_دب_هاندلير_وك_قائمة_دب": "DrissionRecord.handlers.db_handler.ok_list_db",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير": "DrissionRecord.handlers.csv_handler.CSVHandler",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_أضف_بيانات": "DrissionRecord.handlers.csv_handler.CSVHandler.add_data",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_امسح": "DrissionRecord.handlers.csv_handler.CSVHandler.clear",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_روس": "DrissionRecord.handlers.csv_handler.CSVHandler.rows",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_ضبط_بيانات_كول": "DrissionRecord.handlers.csv_handler.CSVHandler.set_data_col",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_ضبط_ديليميتير": "DrissionRecord.handlers.csv_handler.CSVHandler.set_delimiter",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_ضبط_كوت_حرف": "DrissionRecord.handlers.csv_handler.CSVHandler.set_quote_char",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_ضبط_هيدير": "DrissionRecord.handlers.csv_handler.CSVHandler.set_header",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_CSV_هاندلير_ضبط_هيدير_رو": "DrissionRecord.handlers.csv_handler.CSVHandler.set_header_row",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_جلب_اند_ضبط_كسف_هيدير": "DrissionRecord.handlers.csv_handler.get_and_set_csv_header",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_جلب_كسف": "DrissionRecord.handlers.csv_handler.get_csv",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_جلب_كسف_روس": "DrissionRecord.handlers.csv_handler.get_csv_rows",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_جلب_كسف_روس_مفتاح_نوت_صحيح": "DrissionRecord.handlers.csv_handler.get_csv_rows_key_not_True",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_جلب_كسف_روس_مفتاح_هل_صحيح": "DrissionRecord.handlers.csv_handler.get_csv_rows_key_is_True",
    "دريسيون_ريكورد_هاندليرس_كسف_هاندلير_جلب_كسف_روس_ويث_عدد": "DrissionRecord.handlers.csv_handler.get_csv_rows_with_count",
    "دريسيون_ريكورد_هيدير_أساس_هيدير": "DrissionRecord.header.BaseHeader",
    "دريسيون_ريكورد_هيدير_زيرو_هيدير": "DrissionRecord.header.ZeroHeader",
    "دريسيون_ريكورد_هيدير_زيرو_هيدير_جلب_كول": "DrissionRecord.header.ZeroHeader.get_col",
    "دريسيون_ريكورد_هيدير_زيرو_هيدير_جلب_نوم": "DrissionRecord.header.ZeroHeader.get_num",
    "دريسيون_ريكورد_هيدير_زيرو_هيدير_ماك_أدرج_قائمة": "DrissionRecord.header.ZeroHeader.make_insert_list",
    "دريسيون_ريكورد_هيدير_زيرو_هيدير_ماك_أدرج_قائمة_ريوريت": "DrissionRecord.header.ZeroHeader.make_insert_list_rewrite",
    "دريسيون_ريكورد_هيدير_زيرو_هيدير_ماك_نوم_قاموس_ريوريت": "DrissionRecord.header.ZeroHeader.make_num_dict_rewrite",
    "دريسيون_ريكورد_هيدير_كول": "DrissionRecord.header.Col",
    "دريسيون_ريكورد_هيدير_هيدير": "DrissionRecord.header.Header",
    "دريسيون_ريكورد_هيدير_هيدير_جلب_كول": "DrissionRecord.header.Header.get_col",
    "دريسيون_ريكورد_هيدير_هيدير_جلب_مفتاح": "DrissionRecord.header.Header.get_key",
    "دريسيون_ريكورد_هيدير_هيدير_جلب_نوم": "DrissionRecord.header.Header.get_num",
    "دريسيون_ريكورد_هيدير_هيدير_عناصر": "DrissionRecord.header.Header.items",
    "دريسيون_ريكورد_هيدير_هيدير_قيم": "DrissionRecord.header.Header.values",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_أدرج_قائمة": "DrissionRecord.header.Header.make_insert_list",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_أدرج_قائمة_ريوريت": "DrissionRecord.header.Header.make_insert_list_rewrite",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_تشانج_قائمة": "DrissionRecord.header.Header.make_change_list",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_تشانج_قائمة_ريوريت": "DrissionRecord.header.Header.make_change_list_rewrite",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_رو_بيانات": "DrissionRecord.header.Header.make_row_data",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_نوم_قاموس": "DrissionRecord.header.Header.make_num_dict",
    "دريسيون_ريكورد_هيدير_هيدير_ماك_نوم_قاموس_ريوريت": "DrissionRecord.header.Header.make_num_dict_rewrite",
}

DRISSIONRECORD_CONSTS = {
}

IMPORT_MODULES = ['DrissionRecord', 'DrissionRecord.data', 'DrissionRecord.handlers.base_handler', 'DrissionRecord.handlers.byte_handler', 'DrissionRecord.handlers.csv_handler', 'DrissionRecord.handlers.db_handler', 'DrissionRecord.handlers.json_handler', 'DrissionRecord.handlers.jsonl_handler', 'DrissionRecord.handlers.txt_handler', 'DrissionRecord.header', 'DrissionRecord.recorder', 'DrissionRecord.setter', 'DrissionRecord.tools']
IMPORT_CHECK = r"(?<![\w.])(?:DrissionRecord)\."
IMPORT_STATEMENT = "import " + ", ".join(IMPORT_MODULES)

DRISSIONRECORD_HELP = [
    "# drissionrecord - مكتبة DrissionRecord للغة APL",
]

_DRISSIONRECORD_TOKEN = re.compile(
    r"(?P<dot>\.)?"
    r"(?P<word>(?!\d)[\w\u064B-\u065F\u0670]+)"
    r"(?P<open>\s*\()?"
)

USER_NAMES = set()


def _drissionrecord_replace(match):
    dot = match.group("dot")
    word = match.group("word")
    open_paren = match.group("open")
    if word in USER_NAMES:
        return match.group(0)
    if dot:
        return match.group(0)
    if word in DRISSIONRECORD_CONSTS:
        return DRISSIONRECORD_CONSTS[word]
    if word in DRISSIONRECORD_FUNCS:
        return DRISSIONRECORD_FUNCS[word] + (open_paren or "")
    return match.group(0)


def DRISSIONRECORD_SUBSTITUTE(text):
    """يترجم كلمات المكتبة في نص واحد ويُرجع المترجم."""
    if not text:
        return text
    return _DRISSIONRECORD_TOKEN.sub(_drissionrecord_replace, text)

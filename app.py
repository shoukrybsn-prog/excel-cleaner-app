from __future__ import annotations

from io import BytesIO

import openpyxl
import pandas as pd
import streamlit as st

from cleaner import CleaningOptions, clean_excel_dataframe


st.set_page_config(
    page_title="أداة تنظيف ملفات Excel",
    page_icon="📊",
    layout="wide",
)

st.title("تطبيق تنظيف ملفات Excel")
st.caption("أداة ويب لمعالجة ملفات Excel (`xlsx` و`xls`) وتصدير نسخة نظيفة مع تقرير التعديلات.")


def inspect_excel_file(file_bytes: bytes, file_name: str) -> tuple[list[str], int]:
    sheet_names: list[str] = []
    merged_count = 0

    if file_name.lower().endswith(".xlsx"):
        wb = openpyxl.load_workbook(BytesIO(file_bytes), read_only=False, data_only=True)
        sheet_names = wb.sheetnames
        for name in sheet_names:
            merged_count += len(wb[name].merged_cells.ranges)
        wb.close()
    else:
        excel_file = pd.ExcelFile(BytesIO(file_bytes))
        sheet_names = excel_file.sheet_names

    return sheet_names, merged_count


def to_excel_bytes(cleaned_df: pd.DataFrame, report_df: pd.DataFrame) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        cleaned_df.to_excel(writer, index=False, sheet_name="Cleaned_Data")
        report_df.to_excel(writer, index=False, sheet_name="Cleaning_Report")
    output.seek(0)
    return output.getvalue()


uploaded_file = st.file_uploader("ارفع ملف Excel", type=["xlsx", "xls"])

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    sheet_names, merged_count = inspect_excel_file(file_bytes, uploaded_file.name)

    if merged_count > 0:
        st.warning(
            f"تنبيه: يحتوي الملف على {merged_count} نطاق خلايا مدمجة؛ يُنصح بفك دمج العناوين قبل المعالجة لضمان دقة الأعمدة."
        )

    selected_sheet = st.selectbox("اختر ورقة العمل (Sheet)", options=sheet_names)
    raw_df = pd.read_excel(BytesIO(file_bytes), sheet_name=selected_sheet)

    st.subheader("معاينة البيانات قبل التنظيف")
    col_a, col_b = st.columns(2)
    col_a.metric("عدد الصفوف", len(raw_df))
    col_b.metric("عدد الأعمدة", len(raw_df.columns))
    st.dataframe(raw_df.head(20), use_container_width=True)

    st.subheader("إعدادات التنظيف")
    c1, c2, c3 = st.columns(3)

    with c1:
        strip_ws = st.checkbox("إزالة المسافات الزائدة", value=True)
        norm_cols = st.checkbox("توحيد أسماء الأعمدة", value=True)
        norm_ar = st.checkbox("تطبيع الحروف العربية (أ/إ/آ، ى، ة)", value=True)
        rm_diacritics = st.checkbox("إزالة التشكيل العربي", value=True)

    with c2:
        drop_empty = st.checkbox("حذف الصفوف الفارغة بالكامل", value=True)
        drop_dups = st.checkbox("حذف الصفوف المكررة", value=True)
        dup_cols = st.multiselect(
            "أعمدة فحص التكرار (اتركه فارغاً لفحص كل الأعمدة)",
            options=list(raw_df.columns),
        )

    with c3:
        missing_choice = st.selectbox(
            "معالجة القيم المفقودة",
            options=["keep", "drop_rows", "fill_default"],
            format_func=lambda x: {
                "keep": "الإبقاء كما هي",
                "drop_rows": "حذف الصفوف التي تحوي قيماً مفقودة",
                "fill_default": "تعويض القيم المفقودة بقيمة افتراضية",
            }[x],
        )
        default_txt = st.text_input("القيمة الافتراضية للنصوص", value="غير محدد")
        default_num = st.number_input("القيمة الافتراضية للأرقام", value=0.0)

    c4, c5 = st.columns(2)
    with c4:
        num_cols = st.multiselect("أعمدة يجب معاملتها كأرقام", options=list(raw_df.columns))
    with c5:
        dt_cols = st.multiselect("أعمدة يجب معاملتها كتواريخ", options=list(raw_df.columns))

    if st.button("تنفيذ التنظيف", type="primary"):
        options = CleaningOptions(
            strip_whitespace=strip_ws,
            normalize_columns=norm_cols,
            normalize_arabic_text=norm_ar,
            remove_diacritics=rm_diacritics,
            drop_empty_rows=drop_empty,
            drop_duplicates=drop_dups,
            duplicate_subset=dup_cols,
            missing_strategy=missing_choice,
            default_text_value=default_txt,
            default_numeric_value=float(default_num),
            numeric_columns=num_cols,
            date_columns=dt_cols,
        )

        cleaned_df, report_df = clean_excel_dataframe(raw_df, options)

        st.subheader("النتائج بعد التنظيف")
        m1, m2, m3 = st.columns(3)
        m1.metric("الصفوف بعد التنظيف", len(cleaned_df), delta=len(cleaned_df) - len(raw_df))
        m2.metric("الأعمدة بعد التنظيف", len(cleaned_df.columns))
        m3.metric("عدد بنود التقرير", len(report_df))

        st.dataframe(cleaned_df.head(30), use_container_width=True)

        st.subheader("تقرير التعديلات")
        st.dataframe(report_df, use_container_width=True)

        excel_out = to_excel_bytes(cleaned_df, report_df)
        base_name = uploaded_file.name.rsplit(".", 1)[0]
        st.download_button(
            label="تنزيل ملف Excel النظيف والتقرير",
            data=excel_out,
            file_name=f"{base_name}_cleaned.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

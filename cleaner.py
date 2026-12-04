from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any

import pandas as pd


ARABIC_DIACRITICS_RE = re.compile(r"[\u064B-\u065F\u0670]")
MULTISPACE_RE = re.compile(r"\s+")


@dataclass
class CleaningOptions:
    strip_whitespace: bool = True
    normalize_columns: bool = True
    normalize_arabic_text: bool = True
    remove_diacritics: bool = True
    drop_empty_rows: bool = True
    drop_duplicates: bool = True
    duplicate_subset: list[str] = field(default_factory=list)
    missing_strategy: str = "keep"  # "keep" | "drop_rows" | "fill_default"
    default_text_value: str = "غير محدد / Unspecified"
    default_numeric_value: float = 0.0
    numeric_columns: list[str] = field(default_factory=list)
    date_columns: list[str] = field(default_factory=list)


def normalize_arabic(text: str, remove_diacritics: bool = True) -> str:
    value = text
    if remove_diacritics:
        value = ARABIC_DIACRITICS_RE.sub("", value)
    value = re.sub(r"[إأآا]", "ا", value)
    value = re.sub(r"ى", "ي", value)
    value = re.sub(r"ة", "ه", value)
    value = MULTISPACE_RE.sub(" ", value).strip()
    return value


def clean_column_name(col: Any, normalize_ar: bool = True, remove_diacritics: bool = True) -> str:
    name = str(col).strip()
    name = MULTISPACE_RE.sub("_", name)
    if normalize_ar:
        name = normalize_arabic(name, remove_diacritics=remove_diacritics)
    return name or "unnamed_column"


def clean_excel_dataframe(
    df: pd.DataFrame, options: CleaningOptions
) -> tuple[pd.DataFrame, pd.DataFrame]:
    work_df = df.copy()
    changelog: list[dict[str, Any]] = []

    def log_change(step: str, column: str, details: str, affected_rows: int) -> None:
        changelog.append(
            {
                "الخطوة / Step": step,
                "العمود / Column": column,
                "التفاصيل / Details": details,
                "عدد_الصفوف_المتأثرة / Affected_Rows": int(affected_rows),
            }
        )

    if options.normalize_columns:
        rename_map: dict[Any, str] = {}
        seen: dict[str, int] = {}
        for col in work_df.columns:
            new_name = clean_column_name(
                col,
                normalize_ar=options.normalize_arabic_text,
                remove_diacritics=options.remove_diacritics,
            )
            if new_name in seen:
                seen[new_name] += 1
                new_name = f"{new_name}_{seen[new_name]}"
            else:
                seen[new_name] = 1
            if str(col) != new_name:
                rename_map[col] = new_name

        if rename_map:
            work_df = work_df.rename(columns=rename_map)
            log_change(
                "توحيد أسماء الأعمدة / Normalize Column Names",
                "جميع الأعمدة / All Columns",
                f"تمت إعادة تسمية {len(rename_map)} عموداً / Renamed {len(rename_map)} columns",
                len(work_df),
            )

    name_lookup = {
        clean_column_name(
            c,
            normalize_ar=options.normalize_arabic_text,
            remove_diacritics=options.remove_diacritics,
        ): c
        for c in work_df.columns
    }

    def resolve_cols(selected: list[str]) -> list[str]:
        resolved: list[str] = []
        for item in selected:
            if item in work_df.columns:
                resolved.append(item)
            else:
                mapped = clean_column_name(
                    item,
                    normalize_ar=options.normalize_arabic_text,
                    remove_diacritics=options.remove_diacritics,
                )
                if mapped in work_df.columns:
                    resolved.append(mapped)
                elif item in name_lookup:
                    resolved.append(name_lookup[item])
        return list(dict.fromkeys(resolved))

    numeric_cols = resolve_cols(options.numeric_columns)
    date_cols = resolve_cols(options.date_columns)
    dup_subset = resolve_cols(options.duplicate_subset)

    object_cols = work_df.select_dtypes(include=["object", "string"]).columns
    for col in object_cols:
        series = work_df[col]
        non_null_mask = series.notna()
        if not non_null_mask.any():
            continue

        before_vals = series[non_null_mask].astype(str)
        after_vals = before_vals.copy()

        if options.strip_whitespace:
            after_vals = after_vals.map(lambda x: MULTISPACE_RE.sub(" ", x.strip()))

        if options.normalize_arabic_text:
            after_vals = after_vals.map(
                lambda x: normalize_arabic(x, remove_diacritics=options.remove_diacritics)
            )

        after_vals = after_vals.replace({"": pd.NA, "nan": pd.NA, "None": pd.NA, "null": pd.NA})

        changed_count = int((before_vals != after_vals.fillna("")).sum())
        if changed_count > 0:
            work_df.loc[non_null_mask, col] = after_vals
            log_change(
                "تنظيف النصوص والعربية / Clean Text & Arabic",
                str(col),
                "إزالة المسافات الزائدة وتطبيع النصوص / Removed extra spaces and normalized text",
                changed_count,
            )

    for col in numeric_cols:
        if col not in work_df.columns:
            continue
        raw_series = work_df[col]
        cleaned_str = (
            raw_series.astype(str)
            .str.replace(",", "", regex=False)
            .str.replace("٬", "", regex=False)
            .str.strip()
        )
        converted = pd.to_numeric(cleaned_str, errors="coerce")
        invalid_count = int((raw_series.notna() & converted.isna()).sum())
        work_df[col] = converted
        if invalid_count > 0:
            log_change(
                "تحويل نوع رقمي / Convert to Numeric",
                str(col),
                "تم تحويل القيم غير الرقمية إلى قيمة مفقودة / Converted non-numeric values to missing",
                invalid_count,
            )

    for col in date_cols:
        if col not in work_df.columns:
            continue
        raw_series = work_df[col]
        converted_dt = pd.to_datetime(raw_series, errors="coerce")
        invalid_dt_count = int((raw_series.notna() & converted_dt.isna()).sum())
        work_df[col] = converted_dt.dt.strftime("%Y-%m-%d").where(converted_dt.notna(), pd.NA)
        if invalid_dt_count > 0:
            log_change(
                "توحيد صيغة التاريخ / Standardize Date Format",
                str(col),
                "تحويل التواريخ إلى YYYY-MM-DD وتمييز غير الصالح منها / Formatted dates to YYYY-MM-DD and marked invalid ones",
                invalid_dt_count,
            )

    if options.drop_empty_rows:
        before_len = len(work_df)
        work_df = work_df.dropna(how="all")
        removed = before_len - len(work_df)
        if removed > 0:
            log_change(
                "حذف الصفوف الفارغة / Drop Empty Rows",
                "جميع الأعمدة / All Columns",
                "حذف صفوف فارغة بالكامل / Removed completely empty rows",
                removed,
            )

    if options.missing_strategy == "drop_rows":
        before_len = len(work_df)
        work_df = work_df.dropna()
        removed = before_len - len(work_df)
        if removed > 0:
            log_change(
                "حذف صفوف القيم المفقودة / Drop Missing Rows",
                "جميع الأعمدة / All Columns",
                "حذف أي صف يحتوي على قيمة مفقودة / Removed any row with missing values",
                removed,
            )

    elif options.missing_strategy == "fill_default":
        for col in work_df.columns:
            missing_count = int(work_df[col].isna().sum())
            if missing_count == 0:
                continue
            if col in numeric_cols or pd.api.types.is_numeric_dtype(work_df[col]):
                work_df[col] = work_df[col].fillna(options.default_numeric_value)
                fill_label = str(options.default_numeric_value)
            else:
                work_df[col] = work_df[col].fillna(options.default_text_value)
                fill_label = options.default_text_value
            log_change(
                "تعويض القيم المفقودة / Fill Missing Values",
                str(col),
                f"تعويض القيم الفارغة بالقيمة: {fill_label} / Filled missing values with: {fill_label}",
                missing_count,
            )

    if options.drop_duplicates:
        before_len = len(work_df)
        subset = dup_subset if dup_subset else None
        work_df = work_df.drop_duplicates(subset=subset, keep="first")
        removed_dups = before_len - len(work_df)
        if removed_dups > 0:
            scope = ", ".join(subset) if subset else "جميع الأعمدة / All Columns"
            log_change(
                "حذف التكرار / Remove Duplicates",
                scope,
                "الاحتفاظ بأول سجل وحذف المكررات / Kept first record and removed duplicates",
                removed_dups,
            )

    work_df = work_df.reset_index(drop=True)
    changelog_df = pd.DataFrame(changelog)
    if changelog_df.empty:
        changelog_df = pd.DataFrame(
            [
                {
                    "الخطوة / Step": "لا توجد تعديلات / No Changes",
                    "العمود / Column": "-",
                    "التفاصيل / Details": "البيانات مطابقة للإعدادات / Data already matches settings",
                    "عدد_الصفوف_المتأثرة / Affected_Rows": 0,
                }
            ]
        )

    return work_df, changelog_df

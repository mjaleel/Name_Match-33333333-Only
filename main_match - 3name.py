# -*- coding: utf-8 -*-
import streamlit as st
import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from io import BytesIO

# تهيئة الصفحة في Streamlit
st.set_page_config(page_title="مطابقةالاسم الثلاثي", layout="centered")

def normalize_name(name):
    if pd.isnull(name):
        return ""
    # إضافة توحيد 'ي' و 'ى'
    name = str(name).strip().replace("ه", "ة").replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي")
    name = re.sub(r'(عبد)([^\s])', r'\1 \2', name)
    name = re.sub(r'[\u064b-\u0652]', '', name)
    words = " ".join(name.split()).lower().split()
    return " ".join(words[:3])

def comprehensive_match(names_file, database_file, selected_columns):
    try:
        # قراءة الملفات من الذاكرة
        names_df = pd.read_excel(names_file)
        database_df = pd.read_excel(database_file)

        names_df["normalized_name"] = names_df["اسم الموظف"].apply(normalize_name)
        database_df["normalized_name"] = database_df["اسم الموظف"].apply(normalize_name)

        database_df = database_df.drop_duplicates(subset=["normalized_name"])
        
        # إنشاء خريطة (map) لبيانات قاعدة البيانات
        database_map = database_df.set_index("normalized_name")[selected_columns].to_dict(orient="index")

        matched_results = []
        for original_name, normalized_name in zip(names_df["اسم الموظف"], names_df["normalized_name"]):
            match_data = database_map.get(normalized_name)
            
            result_row = {
                "الاسم الأصلي": original_name,
                "الاسم المطابق": match_data["اسم الموظف"] if match_data and "اسم الموظف" in match_data else "",
                "نسبة التطابق": f"100%" if match_data else "",
                "ملاحظة": "✅ تطابق دقيق" if match_data else "❌ لم يتم العثور على تطابق"
            }
            
            for col in selected_columns:
                if col != "اسم الموظف":
                    result_row[col] = match_data.get(col, "") if match_data else ""

            matched_results.append(result_row)

        results_df = pd.DataFrame(matched_results)
        
        if "Iban" in selected_columns:
            iban_counts = results_df["Iban"].value_counts()
            results_df["تنبيه"] = results_df["Iban"].apply(
                lambda x: "⚠️ مكرر" if pd.notnull(x) and x in iban_counts and iban_counts[x] > 1 else ""
            )

        return results_df

    except Exception as e:
        st.error(f"حدث خطأ: {e}")
        return None

def apply_excel_formatting(df):
    try:
        # حفظ DataFrame إلى كائن BytesIO
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='النتائج')
        
        # تحميل الملف لتطبيق التنسيقات
        wb = load_workbook(output)
        ws = wb.active

        for column in ws.columns:
            max_length = 0
            col_letter = column[0].column_letter
            for cell in column:
                try:
                    if cell.value:
                        max_length = max(max_length, len(str(cell.value)))
                except:
                    pass
            adjusted_width = max_length + 2
            ws.column_dimensions[col_letter].width = adjusted_width

        red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
        yellow_fill = PatternFill(start_color="FFFACD", end_color="FFFACD", fill_type="solid")
        
        for row_idx, row_data in enumerate(df.itertuples(), 2):
            note_val = getattr(row_data, 'ملاحظة', None)
            
            if note_val and "❌" in note_val:
                for cell in ws[row_idx]:
                    cell.fill = red_fill
            
            if "تنبيه" in df.columns:
                alert_val = getattr(row_data, 'تنبيه', None)
                if alert_val and "⚠️" in alert_val:
                    for cell in ws[row_idx]:
                        cell.fill = yellow_fill

        # حفظ التغييرات إلى كائن BytesIO جديد
        output_formatted = BytesIO()
        wb.save(output_formatted)
        output_formatted.seek(0)
        return output_formatted

    except Exception as e:
        st.error(f"خطأ في تطبيق تنسيق Excel: {e}")
        return None

# واجهة المستخدم في Streamlit
st.title("أداة مطابقة بيانات Excel")

st.markdown("""
<div style="direction: rtl; text-align: right;">
    <p>هذه الأداة تقوم بمطابقة الأسماء الثلاثية بين ملفي Excel.</p>
</div>
""", unsafe_allow_html=True)

names_file = st.file_uploader("اختر ملف الأسماء (الملف الأول)", type=['xlsx'])
database_file = st.file_uploader("اختر ملف قاعدة البيانات (الملف الثاني)", type=['xlsx'])

if names_file and database_file:
    # قراءة الأعمدة من ملف قاعدة البيانات
    try:
        database_df = pd.read_excel(database_file)
        all_columns = database_df.columns.tolist()
        
        selected_columns = st.multiselect("اختر الأعمدة الإضافية التي تريد إضافتها:", 
                                         [col for col in all_columns if col != "اسم الموظف"])
        
        # إضافة عمود "اسم الموظف" إلى الأعمدة المختارة
        if "اسم الموظف" not in selected_columns:
            selected_columns.insert(0, "اسم الموظف")

        if st.button("بدء مطابقة الاسم الثلاثي"):
            with st.spinner("جاري المعالجة... يرجى الانتظار"):
                results_df = comprehensive_match(names_file, database_file, selected_columns)
                
                if results_df is not None:
                    st.success("تمت المعالجة بنجاح! 🎉")
                    st.write("---")
                    st.subheader("النتائج")
                    st.dataframe(results_df)

                    # تطبيق التنسيق وإنشاء زر التحميل
                    formatted_file = apply_excel_formatting(results_df)
                    if formatted_file:
                        st.download_button(
                            label="تحميل ملف النتائج",
                            data=formatted_file,
                            file_name="matched_results.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
    except Exception as e:
        st.error(f"حدث خطأ في قراءة ملفات Excel: {e}")

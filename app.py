import io
import pandas as pd
import streamlit as st

# إعداد عنوان الصفحة
st.set_page_config(page_title="أداة تحديث التقارير", layout="centered")

st.title("📊 أداة تحديث التقرير اليومي")
st.write("ارفع الملفات المطلوبة لدمجها وتحديث التقرير الرئيسي تلقائيًا.")

# تقسيم الشاشة لعمودين زي الصورة بالظبط
col1, col2 = st.columns(2)

with col1:
    daily_file = st.file_uploader("1. ملف المصدر (اليومي)", type=["xlsx"])

with col2:
    main_file = st.file_uploader("2. التقرير الرئيسي (الهدف)", type=["xlsx"])

# اختيار التاريخ
selected_date = st.date_input("اختر تاريخ اليوم للبيانات")

# زرار التنفيذ
if st.button("تحديث الشيت الآن 🚀", type="primary", use_container_width=True):
    if daily_file and main_file:
        # قراءة ملفات الإكسل
        df_daily = pd.read_excel(daily_file)
        df_main = pd.read_excel(main_file)

        # إضافة عمود التاريخ للبيانات اليومية
        df_daily["التاريخ"] = str(selected_date)

        # دمج البيانات الجديدة تحت القديمة
        updated_df = pd.concat([df_main, df_daily], ignore_index=True)

        st.success(f"تم الدمج بنجاح! إجمالي الصفوف الآن: {len(updated_df)}")

        # تجهيز الملف للتحميل
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            updated_df.to_excel(writer, index=False, sheet_name="Updated_Report")

        # زرار تحميل الملف الناتج
        st.download_button(
            label="📥 تحميل التقرير المحدث (Excel)",
            data=output.getvalue(),
            file_name=f"Updated_Report_{selected_date}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("⚠️ من فضلك ارفع الملفين أولاً قبل الضغط على التحديث.")
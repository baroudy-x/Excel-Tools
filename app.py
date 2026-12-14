import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="حاسبة عمولات المناديب", layout="wide")

st.title("🚚 أداة حساب عمولات المناديب وتجهيز التقرير")
st.write(
    "ارفع شيت الداتا الخام، وهيقوم التطبيق بفلترة التسليمات وحساب عمولة كل"
    " مندوب وتجهيز الشيت النهائي."
)

# رفع الملف
uploaded_file = st.file_uploader(
    "ارفع ملف الإكسل (Excel أو CSV)", type=("xlsx", "xls", "csv")
)

if uploaded_file:
    # قراءة الملف سواء كان Excel أو CSV
    if uploaded_file.name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        excel_file = pd.ExcelFile(uploaded_file)
        sheet_choice = st.selectbox(
            "اختر اسم الشيت اللي فيه البيانات الخام:", excel_file.sheet_names
        )
        df = pd.read_excel(uploaded_file, sheet_name=sheet_choice)

    # تنظيف أسماء الأعمدة من المسافات الزيادة
    df.columns = df.columns.str.strip()

    if "#" in df.columns and "Courier" in df.columns and "Price" in df.columns:
        # 1. فلترة الطلبات المسلمة فقط (True)
        df_delivered = df.loc[
            df["#"].astype(str).str.upper() == "TRUE"
        ].copy()

        # 2. تحديد فئة المنتج والعمولة لكل صف حسب القواعد
        def get_category_and_rate(row):
            prod = str(row.get("Product Name", "")).strip()
            price = pd.to_numeric(row.get("Price", 0), errors="coerce")

            if prod == "ReIssue":
                return "ReIssue", 10
            elif prod == "REP 50":
                return "REP 50", 12
            elif price == 152:
                return prod if prod else "152", 10
            elif price == 550:
                return "550", 25
            elif price in (700, 1100, 1400):
                return str(int(price)), 45
            else:
                return None, 0

        results = df_delivered.apply(get_category_and_rate, axis=1)
        df_delivered["Category"] = [r[0] for r in results]
        df_delivered["Amount"] = [r[1] for r in results]

        # استبعاد الكروت المجانية (اللي ملهاش عمولة)
        df_paid = df_delivered.loc[df_delivered["Amount"] > 0].copy()

        # ترتيب الفئات بنفس ترتيب جدولك
        category_order = (
            "ReIssue",
            "REP 50",
            "Abu Dhabi Islamic Bank",
            "Takka",
            "550",
            "700",
            "1100",
            "1400",
        )

        # بناء الجدول النهائي لكل مندوب
        final_rows = []
        couriers = sorted(df_paid["Courier"].dropna().unique())

        for courier in couriers:
            c_data = df_paid.loc[df_paid["Courier"] == courier]

            # صف عنوان المندوب
            final_rows.append({
                "Row Labels": courier,
                "Count of Product Name": "Count of Product Name",
                "Amount": "Amount",
                "Total": "Total",
            })

            # تجميع الفئات للمندوب
            grouped = (
                c_data.groupby(["Category", "Amount"])
                .size()
                .reset_index(name="Count")
            )

            # ترتيب الفئات
            grouped["SortKey"] = grouped["Category"].apply(
                lambda x: category_order.index(x) if x in category_order else 99
            )
            grouped = grouped.sort_values("SortKey")

            courier_total = 0
            for _, r in grouped.iterrows():
                row_total = r["Count"] * r["Amount"]
                courier_total += row_total
                final_rows.append({
                    "Row Labels": r["Category"],
                    "Count of Product Name": int(r["Count"]),
                    "Amount": int(r["Amount"]),
                    "Total": int(row_total),
                })

            # صف إجمالي المندوب
            final_rows.append({
                "Row Labels": "Total",
                "Count of Product Name": "",
                "Amount": "",
                "Total": int(courier_total),
            })
            # سطر فاضي للفصل بين المناديب
            final_rows.append({
                "Row Labels": "",
                "Count of Product Name": "",
                "Amount": "",
                "Total": "",
            })

        report_df = pd.DataFrame(final_rows)

        st.success(
            f"تمت المعالجة بنجاح! عدد الكروت المسلمة (True): {len(df_delivered)}"
        )
        st.dataframe(report_df, use_container_width=True, height=500)

        # تجهيز ملف الإكسل للتحميل (شيت للتقرير وشيت للداتا المفلترة)
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            report_df.to_excel(
                writer, index=False, sheet_name="Commission_Report"
            )
            df_delivered.drop(columns=["Category", "Amount"]).to_excel(
                writer, index=False, sheet_name="Filtered_True_Data"
            )

        st.download_button(
            label="📥 تحميل شيت العمولات جاهز (Excel)",
            data=output.getvalue(),
            file_name="Courier_Commissions_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.error(
            "⚠️ الشيت المختار لا يحتوي على الأعمدة المطلوبة (# , Courier ,"
            " Price). تأكد من اختيار الشيت الصحيح."
        )

import io
import pandas as pd
import streamlit as st

st.set_page_config(page_title="حاسبة عمولات المناديب", layout="wide")

st.title("🚚 أداة حساب عمولات المناديب من شيت الـ Pivot")
st.write(
    "ارفع شيت التجميع الخام، وهيقوم التطبيق بفلترته وحساب عمولة كل مندوب"
    " وتجهيز التقرير النهائي."
)

uploaded_file = st.file_uploader(
    "ارفع ملف الإكسل أو CSV", type=("xlsx", "xls", "csv")
)

if uploaded_file:
    # قراءة الملف
    if uploaded_file.name.endswith(".csv"):
        df = pd.read_csv(uploaded_file)
    else:
        excel_file = pd.ExcelFile(uploaded_file)
        sheet_choice = st.selectbox(
            "اختر الشيت المطلوب:", excel_file.sheet_names
        )
        df = pd.read_excel(uploaded_file, sheet_name=sheet_choice)

    df.columns = df.columns.str.strip()

    if "Row Labels" in df.columns and "Count of Product Name" in df.columns:
        final_rows = []
        current_courier = None
        current_price = None
        courier_items = []

        # ترتيب العرض المطلوب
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

        def save_courier_block(courier_name, items):
            if not courier_name or not items:
                return

            # تجميع الأعداد لنفس الفئة (مثل دمج كروت 700 مع بعضها)
            summary = {}
            for cat, rate, count in items:
                if cat not in summary:
                    summary[cat] = {"rate": rate, "count": 0}
                summary[cat]["count"] += count

            # عنوان المندوب
            final_rows.append({
                "Row Labels": courier_name,
                "Count of Product Name": "Count of Product Name",
                "Amount": "Amount",
                "Total": "Total",
            })

            # ترتيب الفئات
            sorted_cats = sorted(
                summary.keys(),
                key=lambda x: category_order.index(x)
                if x in category_order
                else 99,
            )

            courier_total = 0
            for cat in sorted_cats:
                cnt = summary[cat]["count"]
                rt = summary[cat]["rate"]
                tot = cnt * rt
                courier_total += tot
                final_rows.append({
                    "Row Labels": cat,
                    "Count of Product Name": int(cnt),
                    "Amount": int(rt),
                    "Total": int(tot),
                })

            # إجمالي المندوب
            final_rows.append({
                "Row Labels": "Total",
                "Count of Product Name": "",
                "Amount": "",
                "Total": int(courier_total),
            })
            # سطر فاصل
            final_rows.append({
                "Row Labels": "",
                "Count of Product Name": "",
                "Amount": "",
                "Total": "",
            })

        # قراءة الشيت سطر بسطر
        for _, row in df.iterrows():
            label = str(row["Row Labels"]).strip()
            count_val = row["Count of Product Name"]

            if not label or label == "nan" or label == "Grand Total":
                continue

            # 1. إذا كانت الخانة المقابلة فارغة -> ده اسم مندوب جديد
            if pd.isna(count_val) or str(count_val).strip() == "":
                save_courier_block(current_courier, courier_items)
                current_courier = label
                current_price = None
                courier_items = []
                continue

            # تحويل العدد لرقم صحيح
            try:
                count_num = int(float(count_val))
            except ValueError:
                continue

            # 2. إذا كان السطر رقم (يمثل فئة السعر: 0, 50, 152, 350, 550, 700, 1100, 1400)
            if label.isdigit():
                current_price = int(label)
                if current_price == 550:
                    courier_items.append(("550", 25, count_num))
                elif current_price in (700, 1100, 1400):
                    courier_items.append((str(current_price), 45, count_num))
                # الأسعار 0 و 350 يتم تجاهلها تلقائياً
                # الأسعار 50 و 152 ننتظر قراءة تفاصيل الكروت اللي تحتها

            # 3. إذا كان السطر اسم منتج تحت فئة 50 أو 152
            else:
                if current_price == 50:
                    if label == "ReIssue":
                        courier_items.append(("ReIssue", 10, count_num))
                    elif label == "REP 50":
                        courier_items.append(("REP 50", 12, count_num))
                elif current_price == 152:
                    courier_items.append((label, 10, count_num))

        # حفظ آخر مندوب في الشيت
        save_courier_block(current_courier, courier_items)

        report_df = pd.DataFrame(final_rows)

        st.success("تم تجهيز شيت العمولات بنجاح! 🎉")
        st.dataframe(report_df, use_container_width=True, height=550)

        # تجهيز ملف الإكسل للتحميل
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            report_df.to_excel(
                writer, index=False, sheet_name="Commission_Report"
            )

        st.download_button(
            label="📥 تحميل شيت العمولات النهائي (Excel)",
            data=output.getvalue(),
            file_name="Final_Courier_Commissions.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.error(
            "⚠️ الشيت يجب أن يحتوي على عمودين باسم: Row Labels و Count of"
            " Product Name"
        )

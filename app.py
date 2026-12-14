import io
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

st.set_page_config(page_title="حاسبة عمولات المناديب", layout="wide")

st.title("🚚 أداة حساب عمولات المناديب من شيت الـ Pivot")
st.write(
    "ارفع شيت التجميع الخام، وهيقوم التطبيق بفلترته وحساب عمولة كل مندوب"
    " وتجهيز التقرير النهائي منسق وجاهز للطباعة."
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

            summary = {}
            for cat, rate, count in items:
                if cat not in summary:
                    summary[cat] = {"rate": rate, "count": 0}
                summary[cat]["count"] += count

            # صف عنوان المندوب
            final_rows.append({
                "Row Labels": courier_name,
                "Count of Product Name": "Count of Product Name",
                "Amount": "Amount",
                "Total": "Total",
                "_type": "header",
            })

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
                    "_type": "data",
                })

            # صف إجمالي المندوب
            final_rows.append({
                "Row Labels": "Total",
                "Count of Product Name": "",
                "Amount": "",
                "Total": int(courier_total),
                "_type": "total",
            })
            # سطر فاصل
            final_rows.append({
                "Row Labels": "",
                "Count of Product Name": "",
                "Amount": "",
                "Total": "",
                "_type": "empty",
            })

        # قراءة الشيت سطر بسطر
        for _, row in df.iterrows():
            label = str(row["Row Labels"]).strip()
            count_val = row["Count of Product Name"]

            if not label or label == "nan" or label == "Grand Total":
                continue

            if pd.isna(count_val) or str(count_val).strip() == "":
                save_courier_block(current_courier, courier_items)
                current_courier = label
                current_price = None
                courier_items = []
                continue

            try:
                count_num = int(float(count_val))
            except ValueError:
                continue

            if label.isdigit():
                current_price = int(label)
                if current_price == 550:
                    courier_items.append(("550", 25, count_num))
                elif current_price in (700, 1100, 1400):
                    courier_items.append((str(current_price), 45, count_num))
            else:
                if current_price == 50:
                    if label == "ReIssue":
                        courier_items.append(("ReIssue", 10, count_num))
                    elif label == "REP 50":
                        courier_items.append(("REP 50", 12, count_num))
                elif current_price == 152:
                    courier_items.append((label, 10, count_num))

        save_courier_block(current_courier, courier_items)

        # تجهيز الجدول للعرض بدون عمود المسلسل
        display_df = pd.DataFrame(final_rows).drop(columns=["_type"])

        st.success("تم تجهيز شيت العمولات بالتنسيق الكامل! 🎉")
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=550)

        # تجهيز ملف الإكسل وتطبيق التنسيقات والألوان
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            # كتابة البيانات بدون صف العناوين العلوي المتكرر وبدون Index
            display_df.to_excel(
                writer, index=False, header=False, sheet_name="Commission_Report"
            )
            ws = writer.sheets["Commission_Report"]

            # تعريف الأنماط والألوان
            bold_font = Font(name="Calibri", size=11, bold=True)
            header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
            regular_font = Font(name="Calibri", size=11)

            header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
            total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")

            thin_side = Side(style="thin", color="BFBFBF")
            double_bottom = Side(style="double", color="000000")
            top_thin = Side(style="thin", color="000000")

            data_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            total_border = Border(left=thin_side, right=thin_side, top=top_thin, bottom=double_bottom)

            # تطبيق التنسيقات على كل صف حسب نوعه
            for idx, item in enumerate(final_rows, start=1):
                row_type = item["_type"]
                if row_type == "empty":
                    continue

                for col_idx in range(1, 5):
                    cell = ws.cell(row=idx, column=col_idx)

                    if row_type == "header":
                        cell.font = header_font
                        cell.fill = header_fill
                        cell.border = data_border
                        cell.alignment = Alignment(
                            horizontal="left" if col_idx == 1 else "center",
                            vertical="center",
                        )
                    elif row_type == "total":
                        cell.font = bold_font
                        cell.fill = total_fill
                        cell.border = total_border
                        cell.alignment = Alignment(
                            horizontal="left" if col_idx == 1 else "center",
                            vertical="center",
                        )
                        if col_idx == 4:
                            cell.number_format = "#,##0"
                    else:
                        cell.font = regular_font
                        cell.border = data_border
                        cell.alignment = Alignment(
                            horizontal="left" if col_idx == 1 else "center",
                            vertical="center",
                        )
                        if col_idx in (2, 3, 4):
                            cell.number_format = "#,##0"

            # ضبط عرض الأعمدة تلقائيًا
            col_widths = {"A": 28, "B": 24, "C": 14, "D": 16}
            for col_letter, width in col_widths.items():
                ws.column_dimensions[col_letter].width = width

        st.download_button(
            label="📥 تحميل شيت العمولات المنسق (Excel)",
            data=output.getvalue(),
            file_name="Final_Courier_Commissions.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.error(
            "⚠️ الشيت يجب أن يحتوي على عمودين باسم: Row Labels و Count of"
            " Product Name"
        )

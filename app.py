import io
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
import pandas as pd
import streamlit as st

st.set_page_config(page_title="حاسبة عمولات المناديب", layout="wide")

st.title("🚚 أداة حساب عمولات المناديب من شيت الـ Pivot")
st.write(
    "ارفع شيت التجميع الخام، وهيقوم التطبيق بتقسيم كل مندوب في جدول مستقل"
    " بألوان مميزة وجاهز للطباعة."
)

uploaded_file = st.file_uploader(
    "ارفع ملف الإكسل أو CSV", type=("xlsx", "xls", "csv")
)

if uploaded_file:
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
        courier_counter = 0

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
            global courier_counter
            if not courier_name or not items:
                return

            summary = {}
            for cat, rate, count in items:
                if cat not in summary:
                    summary[cat] = {"rate": rate, "count": 0}
                summary[cat]["count"] += count

            c_idx = courier_counter
            courier_counter += 1

            # صف عنوان المندوب (بداية الجدول المستقل)
            final_rows.append({
                "Row Labels": courier_name,
                "Count of Product Name": "Count of Product Name",
                "Amount": "Amount",
                "Total": "Total",
                "_type": "header",
                "_c_idx": c_idx,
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
                    "_c_idx": c_idx,
                })

            # صف إجمالي المندوب (نهاية الجدول المستقل)
            final_rows.append({
                "Row Labels": "Total",
                "Count of Product Name": "",
                "Amount": "",
                "Total": int(courier_total),
                "_type": "total",
                "_c_idx": c_idx,
            })

            # سطرين فاضيين للفصل الواضح بين كل جدول والتاني
            for _ in range(2):
                final_rows.append({
                    "Row Labels": "",
                    "Count of Product Name": "",
                    "Amount": "",
                    "Total": "",
                    "_type": "empty",
                    "_c_idx": -1,
                })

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

        display_df = pd.DataFrame(final_rows).drop(columns=["_type", "_c_idx"])

        st.success(f"تم تجهيز {courier_counter} جدول منفصل للمناديب بنجاح! 🎉")
        st.dataframe(display_df, use_container_width=True, hide_index=True, height=550)

        # تجهيز ملف الإكسل وتطبيق التنسيقات والألوان المميزة لكل جدول
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            display_df.to_excel(
                writer, index=False, header=False, sheet_name="Commission_Report"
            )
            ws = writer.sheets["Commission_Report"]
            ws.views.sheetView[0].showGridLines = True

            # مجموعة ألوان احترافية تتبدل تلقائيًا بين كل مندوب واللي بعده
            palettes = [
                {"header": "1F4E78", "zebra": "F2F6FA", "total": "D9E1F2"},  # أزرق كحلي
                {"header": "275317", "zebra": "F3F8F1", "total": "DCEAD6"},  # أخضر زيتي
                {"header": "833C0C", "zebra": "FDF5F0", "total": "F8CBAD"},  # بني برتقالي
                {"header": "4C2673", "zebra": "F6F2FA", "total": "E4D8F0"},  # بنفسجي داكن
                {"header": "005A64", "zebra": "F0F8F9", "total": "D0E9EC"},  # تركواز داكن
            ]

            header_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
            bold_font = Font(name="Calibri", size=11, bold=True, color="000000")
            regular_font = Font(name="Calibri", size=11, color="000000")

            thick_border = Side(style="medium", color="000000")
            thin_border = Side(style="thin", color="BFBFBF")
            double_bottom = Side(style="double", color="000000")

            data_row_counter = 0

            for idx, item in enumerate(final_rows, start=1):
                row_type = item["_type"]
                c_idx = item["_c_idx"]

                if row_type == "empty":
                    ws.row_dimensions[idx].height = 14
                    data_row_counter = 0
                    continue

                palette = palettes[c_idx % len(palettes)]
                header_fill = PatternFill(start_color=palette["header"], end_color=palette["header"], fill_type="solid")
                total_fill = PatternFill(start_color=palette["total"], end_color=palette["total"], fill_type="solid")
                zebra_fill = PatternFill(start_color=palette["zebra"], end_color=palette["zebra"], fill_type="solid")
                white_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

                if row_type == "header":
                    ws.row_dimensions[idx].height = 24
                    data_row_counter = 0
                elif row_type == "total":
                    ws.row_dimensions[idx].height = 22
                else:
                    ws.row_dimensions[idx].height = 19
                    data_row_counter += 1

                for col_idx in range(1, 5):
                    cell = ws.cell(row=idx, column=col_idx)

                    # تحديد حدود الجدول الخارجية السميكة لكل مندوب
                    left_side = thick_border if col_idx == 1 else thin_border
                    right_side = thick_border if col_idx == 4 else thin_border

                    if row_type == "header":
                        cell.font = header_font
                        cell.fill = header_fill
                        cell.border = Border(
                            left=left_side, right=right_side, top=thick_border, bottom=thick_border
                        )
                        cell.alignment = Alignment(
                            horizontal="left" if col_idx == 1 else "center",
                            vertical="center",
                        )
                    elif row_type == "total":
                        cell.font = bold_font
                        cell.fill = total_fill
                        cell.border = Border(
                            left=left_side, right=right_side, top=thick_border, bottom=double_bottom
                        )
                        cell.alignment = Alignment(
                            horizontal="left" if col_idx == 1 else "center",
                            vertical="center",
                        )
                        if col_idx == 4:
                            cell.number_format = "#,##0"
                    else:
                        cell.font = regular_font
                        cell.fill = zebra_fill if data_row_counter % 2 == 0 else white_fill
                        cell.border = Border(
                            left=left_side, right=right_side, top=thin_border, bottom=thin_border
                        )
                        cell.alignment = Alignment(
                            horizontal="left" if col_idx == 1 else "center",
                            vertical="center",
                        )
                        if col_idx in (2, 3, 4):
                            cell.number_format = "#,##0"

            col_widths = {"A": 28, "B": 24, "C": 14, "D": 16}

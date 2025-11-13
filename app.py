import streamlit as st
import pandas as pd
from io import BytesIO
import os
import streamlit.components.v1 as components
import datetime
import boto3


def get_s3_client():
    aws_conf = st.secrets["aws"]
    return boto3.client(
        "s3",
        aws_access_key_id=aws_conf["access_key_id"],
        aws_secret_access_key=aws_conf["secret_access_key"],
        region_name=aws_conf["region"],
    )


def load_driver_df_from_s3():
    aws_conf = st.secrets["aws"]
    s3 = get_s3_client()
    obj = s3.get_object(Bucket=aws_conf["bucket"], Key=aws_conf["driver_key"])
    data = obj["Body"].read()
    return pd.read_excel(BytesIO(data))


def save_driver_df_to_s3(df: pd.DataFrame):
    aws_conf = st.secrets["aws"]
    s3 = get_s3_client()

    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False)
    buffer.seek(0)

    s3.put_object(
        Bucket=aws_conf["bucket"],
        Key=aws_conf["driver_key"],
        Body=buffer.getvalue(),
        ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


st.set_page_config(layout="wide")
st.title("📦 Warehouse Data Processor")

# Step 1: Warehouse and Batch Input
st.subheader("1️⃣ Select Warehouse and Input Batch Info")
warehouse = st.selectbox("Select Warehouse", ["SEA", "BOI", "EUG", "PDX", "GEG"])

st.markdown("### Paste 5 Batch Numbers (one per line)")
batch_input = st.text_area(
    "Example:",
    value="\n".join(
        [
            "GESUB-202505310934",
            "GESUB-202506010735",
            "GESUB-202506021210",
            "GESUB-202506030726",
            "GESUB-202506040814",
        ]
    ),
    height=150,
)
today = datetime.date.today()
start_default = today - datetime.timedelta(days=5)
end_default = today - datetime.timedelta(days=1)

start_date, end_date = st.date_input(
    "Select Date Range",
    value=[start_default, end_default],
)

batch_df = None
if batch_input and start_date and end_date:
    batch_lines = [
        line.strip() for line in batch_input.strip().splitlines() if line.strip()
    ]
    date_range = pd.date_range(start=start_date, end=end_date)
    num_days = len(date_range)

    if len(batch_lines) != num_days:
        st.error(f"❗ Please paste exactly {num_days} batch numbers (1 per day).")
    else:
        batch_df = pd.DataFrame({"sub_reference": batch_lines, "Date": date_range})
        st.success("✅ Batches and dates assigned successfully.")
        st.dataframe(batch_df)


# Step 2: Upload main file
st.subheader("2️⃣ Upload Main Data File (CSV or Excel)")
data_file = st.file_uploader(
    "Upload .csv or .xlsx file (max 200MB)", type=["csv", "xlsx"]
)


try:
    driver_df = load_driver_df_from_s3()
except Exception as e:
    st.error(f"❌ Failed to load driver_group.xlsx from S3: {e}")
    driver_df = None

if driver_df is not None and "service_number" in driver_df.columns:
    driver_df["service_number"] = (
        driver_df["service_number"].astype(str).str.replace(r"\.0$", "", regex=True)
    )

# Step 4: Process if all present
if data_file and batch_df is not None and driver_df is not None:
    df = (
        pd.read_csv(data_file)
        if data_file.name.endswith(".csv")
        else pd.read_excel(data_file)
    )
    if "service_number" in df.columns:
        df["service_number"] = (
            df["service_number"].astype(str).str.replace(r"\.0$", "", regex=True)
        )

    # Clean and transform
    df = df.drop(columns=["199_pathtime"], errors="ignore").drop_duplicates()
    df = df[~df["state"].isin([203, 213, 219, 220, 228, 230])]
    df["WHS"] = df["warehouse"].str.extract(r"(^\w{3})")

    # Merge with batch info
    merged = pd.merge(df, batch_df, how="left", on="sub_reference")

    # Merge with driver group
    if "service_number" not in merged.columns:
        st.error("❌ 'service_number' column is missing in your uploaded file.")
    else:
        final = pd.merge(merged, driver_df, how="left", on=["service_number", "WHS"])

        # Step: Ask user to fill in missing Uncode_name (DSP NAME)
        missing = final[final["Uncode_name"].isna()][
            ["service_number", "WHS"]
        ].drop_duplicates()

        if not missing.empty:
            st.warning("⚠️ Missing DSP NAME(s) detected. Please fill them below:")

            updates = []
            for _, row in missing.iterrows():
                service = row["service_number"]
                whs = row["WHS"]
                key = f"{service}_{whs}"
                name = st.text_input(f"DSP NAME for Service {service} ({whs})", key=key)
                if name:
                    updates.append(
                        {"service_number": service, "WHS": whs, "Uncode_name": name}
                    )

            if updates and st.button("🔁 Save & Re-Merge DSP NAMEs"):
                update_df = pd.DataFrame(updates)

                # Merge new updates into driver_df 并保存回 S3
                driver_df = pd.concat([driver_df, update_df], ignore_index=True)
                driver_df = driver_df.drop_duplicates(subset=["service_number", "WHS"])

                # 🔄 保存到 S3（替代本地 to_excel）
                save_driver_df_to_s3(driver_df)

                st.success("✅ Updates saved to S3 driver_group.xlsx.")

                # Re-merge with updated driver_df
                final = pd.merge(
                    merged, driver_df, how="left", on=["service_number", "WHS"]
                )

        # Normalize Uncode_name to prevent duplicate grouping
        final["Uncode_name"] = final["Uncode_name"].astype(str).str.strip()

        # Prepare final table
        display = final.rename(
            columns={
                "service_number": "driver_number",
                "Date": "Dispatch Date派件时间",
                "Uncode_name": "DSP NAME",
            }
        )

        display = display[
            [
                "tno",
                "warehouse",
                "state",
                "driver_number",
                "Dispatch Date派件时间",
                "DSP NAME",
            ]
        ]

        # Add header row
        first_date = batch_df["Date"].min().strftime("%Y-%m-%d")
        last_date = batch_df["Date"].max().strftime("%Y-%m-%d")
        header_row = pd.DataFrame(
            [
                [
                    "近五日未返仓包裹\\Parcels Need to Return to Warehouse",
                    "",
                    "",
                    first_date,
                    "to/至",
                    last_date,
                ]
            ],
            columns=display.columns,
        )

        export_df = pd.concat([header_row, display], ignore_index=True)

        # Group by DSP NAME and display each
        st.subheader("📊 Final Table by DSP NAME")
        st.markdown(
            "🟡 Rows with `state == 202` (e.g., in transit)<br>🔴 Rows with `state == 218` (e.g., inactive packages)",
            unsafe_allow_html=True,
        )

        grouped = display.copy()
        grouped["DSP NAME"] = grouped["DSP NAME"].astype(str).str.strip()
        for name, group_df in grouped.groupby("DSP NAME"):
            st.markdown(f"### 👤 {name}")
            st.dataframe(group_df.reset_index(drop=True))

            # Convert the group table to HTML
            def style_row(row):
                state = row["state"]
                style = ""
                if state == 202:
                    style = 'style="background-color: #fff59d;"'  # Yellow
                elif state == 218:
                    style = 'style="background-color: #ef9a9a;"'  # Red
                return (
                    f"<tr {style}>"
                    + "".join(f"<td>{val}</td>" for val in row.values)
                    + "</tr>"
                )

            # Build styled table manually
            table_rows = "\n".join(style_row(row) for _, row in group_df.iterrows())
            table_header = "".join(f"<th>{col}</th>" for col in group_df.columns)
            data_html = f"""
            <table class="styled-table">
                <thead><tr>{table_header}</tr></thead>
                <tbody>{table_rows}</tbody>
            </table>
            """

            # Combine title row with actual data table
            first_date_str = pd.to_datetime(first_date).strftime("%Y-%m-%d")
            last_date_str = pd.to_datetime(end_date).strftime("%Y-%m-%d")

            header_html = f"""
            <table class="styled-header">
                <tr>
                    <td colspan="3"><b>近五日未返仓包裹\\Parcels Need to Return to Warehouse</b></td>
                    <td>{first_date_str}</td>
                    <td><b>to/至</b></td>
                    <td>{last_date_str}</td>
                </tr>
            </table>
            """

            # Combine header + table
            html_table = header_html + data_html

            copy_script = f"""
            <html>
            <head>
                <style>
                    .styled-table {{
                        font-family: Arial, sans-serif;
                        border-collapse: collapse;
                        width: 100%;
                        font-size: 16px;
                    }}
                    .styled-table th, .styled-table td {{
                        border: 1px solid #ddd;
                        padding: 14px 10px;
                        text-align: center;
                    }}
                    .styled-table tr:nth-child(even) {{ background-color: #f2f2f2; }}
                    .styled-table th {{
                        background-color: #4CAF50;
                        color: white;
                        font-size: 18px;
                        padding: 16px 10px;
                    }}

                    .styled-header {{
                        font-family: Arial, sans-serif;
                        font-size: 30px;
                        font-weight: bold;
                        padding: 16px;
                        width: 100%;
                        text-align: center;
                    }}
                    .styled-header td {{
                        padding: 12px;
                        font-size: 30px;
                    }}
                </style>
            </head>
            <body>
                <button onclick="copyToClipboard()">📋 Copy Table as Image</button><br><br>
                <div id="capture">{html_table}</div>
                <script src="https://html2canvas.hertzen.com/dist/html2canvas.min.js"></script>
                <script>
                    function copyToClipboard() {{
                        html2canvas(document.querySelector("#capture")).then(canvas => {{
                            canvas.toBlob(blob => navigator.clipboard.write([new ClipboardItem({{'image/png': blob}})]));
                            alert("✅ Table copied to clipboard as image.");
                        }});
                    }}
                </script>
            </body>
            </html>
            """
            components.html(copy_script, height=600)

        # Export full table (with header)
        def to_excel(df):
            output = BytesIO()
            with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
                first_date_str = batch_df["Date"].min().strftime("%Y/%m/%d")
                last_date_str = batch_df["Date"].max().strftime("%Y/%m/%d")

                title_row = pd.DataFrame(
                    [
                        [
                            "近五日未返仓包裹\\Parcels Need to Return to Warehouse",
                            "",
                            "",
                            first_date_str,
                            "to/至",
                            last_date_str,
                        ]
                    ],
                    columns=df.columns,
                )

                combined = pd.concat([title_row, df], ignore_index=True)
                combined.to_excel(writer, index=False, sheet_name="Final")

            return output.getvalue()

        st.download_button(
            "⬇️ Download Full Table as Excel",
            to_excel(export_df),
            file_name="final_table.xlsx",
        )

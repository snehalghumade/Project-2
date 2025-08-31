# app.py
import streamlit as st
import pandas as pd
import matplotlib.pyplot as plt
from io import BytesIO
import xlsxwriter
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
import zipfile
import tempfile
import os

st.set_page_config(page_title="Student Marks → Charts & Reports", layout="wide")

st.title("Teacher Report Generator — Excel → Charts → PDF/Excel")
st.markdown(
    """
Upload an Excel file with columns: **Roll**, **Name**, and one or more **subject columns** (e.g. Math, Science).
The app will create a bar chart for each student and let you download:
- A combined Excel file with chart images inserted next to each student's row.
- A ZIP containing individual PDF reports (one per student).
"""
)

# Sample template generator
def make_sample_template():
    df = pd.DataFrame([
        {"Roll": 1, "Name": "Asha", "Math": 78, "Science": 85, "English": 72},
        {"Roll": 2, "Name": "Ravi", "Math": 92, "Science": 88, "English": 95},
        {"Roll": 3, "Name": "Maya", "Math": 65, "Science": 70, "English": 68},
    ])
    b = BytesIO()
    with pd.ExcelWriter(b, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Marks")
    b.seek(0)
    return b

col1, col2 = st.columns([1, 3])
with col1:
    st.header("Template")
    st.caption("Download and fill (or upload your own Excel with same format).")
    sample = make_sample_template()
    st.download_button("Download Excel template", sample, "marks_template.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

with col2:
    uploaded = st.file_uploader("Upload Excel with student marks", type=["xlsx", "xls", "csv"])
    st.info("Expect columns: Roll, Name, Subject1, Subject2, ... (subject columns contain numeric marks).")

if uploaded is not None:
    # read uploaded file
    try:
        if uploaded.name.endswith(".csv"):
            df = pd.read_csv(uploaded)
        else:
            df = pd.read_excel(uploaded)
    except Exception as e:
        st.error(f"Could not read the file: {e}")
        st.stop()

    # Basic validation: must have Roll and Name
    required = ["Roll", "Name"]
    if not all(col in df.columns for col in required):
        st.error(f"Uploaded file must contain columns: {required}. Found columns: {list(df.columns)}")
        st.stop()

    # Identify subject columns (everything except Roll & Name)
    subject_cols = [c for c in df.columns if c not in required]
    if len(subject_cols) == 0:
        st.error("No subject columns detected. Add columns after Roll and Name that hold marks (numeric).")
        st.stop()

    st.success(f"Detected subject columns: {subject_cols}")
    st.dataframe(df.head(20))

    # Option to set min/max y-axis, chart size
    st.sidebar.header("Chart options")
    chart_height = st.sidebar.slider("Chart height (pixels)", 200, 800, 300)
    chart_width = st.sidebar.slider("Chart width (pixels)", 300, 1200, 700)
    y_max_choice = st.sidebar.number_input("Optional Y-axis max (0 to leave autoscale)", min_value=0, value=0)
    generate_btn = st.button("Generate Reports (Excel + PDF ZIP)")

    if generate_btn:
        st.info("Generating charts and files...")
        # temporary storage
        tmpdir = tempfile.mkdtemp(prefix="student_reports_")

        # For Excel: create workbook using xlsxwriter to allow images insertion
        excel_out = BytesIO()
        workbook = xlsxwriter.Workbook(excel_out, {'in_memory': True})
        worksheet = workbook.add_worksheet("MarksWithCharts")

        # Write headers: original columns plus "Chart"
        header_format = workbook.add_format({'bold': True})
        for c_idx, colname in enumerate(df.columns.tolist()):
            worksheet.write(0, c_idx, colname, header_format)
        chart_col_idx = len(df.columns)
        worksheet.write(0, chart_col_idx, "Chart", header_format)

        # Iterate students
        pdf_paths = []
        for row_idx, row in df.iterrows():
            # write the data row to excel
            for c_idx, colname in enumerate(df.columns.tolist()):
                worksheet.write(row_idx + 1, c_idx, row[colname])

            # prepare subject names and marks
            subj_names = []
            marks = []
            for s in subject_cols:
                try:
                    val = float(row[s])
                except Exception:
                    # treat non-numeric as 0
                    val = 0.0
                subj_names.append(str(s))
                marks.append(val)

            # create bar chart in-memory (matplotlib)
            fig, ax = plt.subplots(figsize=(chart_width / 100, chart_height / 100))
            ax.bar(subj_names, marks)
            ax.set_title(f"{row['Name']} (Roll: {row['Roll']})")
            ax.set_ylabel("Marks")
            ax.set_ylim(0, y_max_choice if y_max_choice > 0 else max(marks + [1]) * 1.1)
            ax.set_xticklabels(subj_names, rotation=45, ha='right')
            plt.tight_layout()

            img_bytes = BytesIO()
            fig.savefig(img_bytes, format='png', dpi=150)
            plt.close(fig)
            img_bytes.seek(0)

            # Save image to temp file for later PDF insertion and excel insertion
            img_filename = os.path.join(tmpdir, f"chart_row{row_idx+1}_{row['Roll']}.png")
            with open(img_filename, "wb") as f:
                f.write(img_bytes.getbuffer())

            # Insert image into excel at appropriate position
            # We aim to insert it in the chart_col_idx column, vertical position based on row
            # xlsxwriter positions images by pixel offsets; we'll place them anchored to a cell
            cell_location = xlsxwriter.utility.xl_rowcol_to_cell(row_idx + 1, chart_col_idx)
            worksheet.insert_image(cell_location, img_filename, {'x_scale': 0.6, 'y_scale': 0.6, 'x_offset': 5, 'y_offset': 5})

            # Create a PDF for this student using reportlab
            pdf_path = os.path.join(tmpdir, f"{row['Roll']}_{row['Name']}.pdf")
            c = canvas.Canvas(pdf_path, pagesize=A4)
            width, height = A4
            left_margin = 50
            top = height - 50

            # student details text
            text_lines = [
                f"Name: {row['Name']}",
                f"Roll: {row['Roll']}",
            ]
            # add marks lines
            for s, m in zip(subj_names, marks):
                text_lines.append(f"{s}: {m}")

            # draw text
            text_obj = c.beginText()
            text_obj.setTextOrigin(left_margin, top)
            text_obj.setLeading(18)
            text_obj.setFont("Helvetica", 12)
            for tl in text_lines:
                text_obj.textLine(tl)
            c.drawText(text_obj)

            # place the image below the text
            img_width = 400
            img_height = 250
            img_x = left_margin
            img_y = top - 200 - img_height/2
            try:
                c.drawImage(img_filename, img_x, img_y, width=img_width, height=img_height)
            except Exception as e:
                # fallback: ignore image if cannot be drawn
                print("Could not draw image on PDF:", e)

            c.showPage()
            c.save()
            pdf_paths.append(pdf_path)

        # finalize workbook
        workbook.close()
        excel_out.seek(0)

        # create ZIP containing all PDFs
        zip_buffer = BytesIO()
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
            # add all pdfs
            for p in pdf_paths:
                zf.write(p, arcname=os.path.basename(p))
            # also add the Excel version with charts as a file inside the zip
            zf.writestr("marks_with_charts.xlsx", excel_out.getvalue())
        zip_buffer.seek(0)

        # Also expose Excel separately (streamlit download button needs bytes)
        st.success("Generated files successfully.")
        st.download_button("Download combined Excel (with charts)", excel_out.getvalue(), "marks_with_charts.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.download_button("Download ZIP of PDFs + Excel", zip_buffer.getvalue(), "student_reports.zip", "application/zip")

        st.info(f"Temporary files stored in: {tmpdir} (deleted on server shutdown).")

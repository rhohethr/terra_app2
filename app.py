
import os
import pandas as pd
import shutil
from flask import Flask, request, render_template, send_from_directory, flash, redirect, url_for
from werkzeug.utils import secure_filename
from reportlab.lib.pagesizes import landscape, A4
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors

pd.set_option("future.no_silent_downcasting", True)

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['REPORTS_FOLDER'] = 'reports'
app.config['SECRET_KEY'] = 'supersecretkey'
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)
os.makedirs(app.config['REPORTS_FOLDER'], exist_ok=True)

# --- Functions from merges/app_1.py ---
def update_excel_file(file1_path, file2_path, output_path):
    sheet_name = 'Sheet1'
    rows_to_skip = 6

    try:
        header_df = pd.read_excel(file1_path, sheet_name=sheet_name, header=None, nrows=rows_to_skip)
    except FileNotFoundError:
        header_df = pd.DataFrame()
    except Exception as e:
        flash(f"Could not read header from {os.path.basename(file1_path)}: {e}")
        header_df = pd.DataFrame()

    try:
        df1 = pd.read_excel(file1_path, sheet_name=sheet_name, skiprows=rows_to_skip)
        if df1.empty:
            df1 = pd.DataFrame()
    except FileNotFoundError:
        df1 = pd.DataFrame()
    except Exception as e:
        flash(f"Could not read data from {os.path.basename(file1_path)}: {e}")
        df1 = pd.DataFrame()

    try:
        df2 = pd.read_excel(file2_path, sheet_name=sheet_name, skiprows=rows_to_skip)
    except FileNotFoundError:
        flash(f"The source file {os.path.basename(file2_path)} was not found.")
        return
    except Exception as e:
        flash(f"Error reading data from {os.path.basename(file2_path)}: {e}")
        return

    if df1.empty:
        updated_df = df2
    else:
        cols = df2.columns
        df1 = df1.reindex(columns=cols)
        col_list_to_merge = ["Location No.","Land Aggregator","Land Owner Name","Village","Survey Nos","Land Type","Acquisition Type","Land Area acre"] #
        merged = pd.merge(df1, df2, on=col_list_to_merge, how="outer", suffixes=("_t1", "_t2"))

        for col in set(df1.columns) & set(df2.columns):
            if col not in col_list_to_merge:
                merged[col] = merged[f"{col}_t2"].fillna(merged[f"{col}_t1"])

        keep_cols = list(df1.columns.union(df2.columns))
        updated_df = merged[keep_cols]

        for col in updated_df.columns:
            if pd.api.types.is_object_dtype(updated_df[col]):
                updated_df[col] = pd.to_datetime(updated_df[col], errors="ignore")
        
        updated_df = updated_df.copy()
        for col in updated_df.select_dtypes(include=["datetime64[ns]"]).columns:
            updated_df[col] = updated_df[col].dt.strftime("%d-%b-%Y").str.upper()

    if not updated_df.empty:
        if output_path != file1_path and os.path.exists(file1_path):
            shutil.copy(file1_path, output_path)

        mode = 'a' if os.path.exists(output_path) else 'w'

        with pd.ExcelWriter(output_path, engine='openpyxl', mode=mode, if_sheet_exists='overlay') as writer:
            header_df.to_excel(writer, sheet_name=sheet_name, startrow=rows_to_skip, index=False, header=False)
            updated_df.to_excel(writer, sheet_name=sheet_name, startrow=rows_to_skip, index=False)

        flash(f"Successfully updated {os.path.basename(output_path)} with new entries.")
    else:
        flash(f"No new entries found in {os.path.basename(file2_path)} to add to {os.path.basename(file1_path)}.")

# --- Functions from flask_app/app.py ---
def generate_identified_report(file_path, output_path):
    rows_to_skip = 6
    sheet_name = 'Sheet1'
    df = pd.read_excel(file_path, sheet_name=sheet_name, skiprows=rows_to_skip, usecols='B:AU')

    qthree_list = ["Owner Identify"]
    qfour_list = ["KYC (Aadhar, PAN, Bank Pass Book) from all legal heirs", "Family Tree", "Death Certificate if applicable", "NOC from Bank/ Society","Old sale deed, Mortgage/Discharge deeds if any"]
    qfive_list = ["RTC Old (From 1964 to 2000)", "RTC New (From 2001 to 2025)", "EC Old  (From 1964 to 2000)", "EC New (From 2001 to 2025)", "Mutation Entry (ME) Old ( From 1964 to 2000)","Mutation Record (MR) New (From 2001to 2025)","Akaraband","Tippani","PT Sheet if available"]
    qsix_list = ["Local Legal scrutiny-1", "Legal -1 clearance"]
    qseven_list = ["Submission to Group Legal"]
    qeight_list = ["Legal-2 clearance"]
    qnine_list = ["Deed registration  Date"]

    missing_rows_qthree = df[df[qthree_list].notnull().all(axis=1)]
    missing_rows_qfour = df[df[qfour_list].notnull().all(axis=1)]
    missing_rows_qfive = df[df[qfive_list].notnull().all(axis=1)]
    missing_rows_qsix = df[df[qsix_list].notnull().all(axis=1)]
    missing_rows_qseven = df[df[qseven_list].notnull().all(axis=1)]
    missing_rows_qeight = df[df[qeight_list].notnull().all(axis=1)]
    missing_rows_qnine = df[df[qnine_list].notnull().all(axis=1)]

    identifier_column_list = ["Location No.","Land Aggregator","Land Owner Name","Village","Survey Nos","Land Type","Acquisition Type","Land Area acre"]
    smaller_list = ["Location No.","Land Aggregator"]
    Quest3_list = identifier_column_list + qthree_list
    Quest3a_list = smaller_list + qthree_list
    Quest4_list = identifier_column_list + qfour_list
    Quest5_list = identifier_column_list + qfive_list
    Quest6_list = identifier_column_list + qsix_list
    Quest7_list = identifier_column_list + qseven_list
    Quest8_list = identifier_column_list + qeight_list
    Quest9_list = identifier_column_list + qnine_list

    col4_rename_dict = {"KYC (Aadhar, PAN, Bank Pass Book) from all legal heirs":"KYC",
                       "Death Certificate if applicable":"Death certificate",
                       "NOC from Bank/ Society":"NOC",
                        "Old sale deed, Mortgage/Discharge deeds if any":"Deeds"}

    col5_rename_dict = {"RTC Old (From 1964 to 2000)":"RTC Old",
                       "RTC New (From 2001 to 2025)":"RTC New",
                       "EC Old  (From 1964 to 2000)":"EC Old",
                        "EC New (From 2001 to 2025)":"EC New",
                       "Mutation Entry (ME) Old ( From 1964 to 2000)":"Mutn Entry Old",
                        "Mutation Record (MR) New (From 2001to 2025)":"Mutn Record New",
                        "PT Sheet if available":"PT Sheet"}

    Question3 = "No of Location land owners identified - Details"
    Question3a = "No of Location land owners identified with land aggregator"
    Question4 = "No of location land ownership documents collected"
    Question5 = "No of locations revenue documents collected"
    Question6 = "No of legal dd completed"
    Question7 = "No of location documents given for legal clearance for NTPC "
    Question8 = "Documents cleared by NTPC for registration"
    Question9 = "Registration completed"

    question_ans_list = [(Question3,missing_rows_qthree[Quest3_list]),
                         (Question3a,missing_rows_qthree[Quest3a_list]),
                        (Question4,missing_rows_qfour[Quest4_list].rename(columns=col4_rename_dict)),
                        (Question5,missing_rows_qfive[Quest5_list].rename(columns=col5_rename_dict)),
                        (Question6,missing_rows_qsix[Quest6_list]),
                        (Question7,missing_rows_qseven[Quest7_list]),
                        (Question8,missing_rows_qeight[Quest8_list]),
                        (Question9,missing_rows_qnine[Quest9_list])]

    doc = SimpleDocTemplate(output_path, pagesize=landscape(A4))
    styles = getSampleStyleSheet()
    story = []

    for q_text,answer_df in question_ans_list:
        story.append(Paragraph(f"<b>Q: {q_text}</b>", styles["Heading3"]))
        story.append(Spacer(1, 6))

        if not answer_df.empty:
            df_display = answer_df.astype(str).replace("nan", "")
            data = [answer_df.columns.tolist()] + df_display.values.tolist()
            table = Table(data, colWidths = 70, repeatRows = 1)
            
            style = TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ])

            for row_idx in range(answer_df.shape[0]):
                for col_idx in range(answer_df.shape[1]):
                    if pd.isna(answer_df.iat[row_idx, col_idx]):
                        style.add('BACKGROUND', (col_idx, row_idx+1), (col_idx, row_idx+1), colors.lightcoral)

            table.setStyle(style)
            story.append(table)
        else:
            story.append(Paragraph("No matching records found.", styles["Normal"]))
        story.append(Spacer(1, 12))
    doc.build(story)

def generate_not_identified_report(file_path, output_path):
    rows_to_skip = 6
    sheet_name = 'Sheet1'
    df = pd.read_excel(file_path, sheet_name=sheet_name, skiprows=rows_to_skip, usecols='B:AU')

    qthree_list = ["Owner Identify"]
    qfour_list = ["KYC (Aadhar, PAN, Bank Pass Book) from all legal heirs", "Family Tree", "Death Certificate if applicable", "NOC from Bank/ Society","Old sale deed, Mortgage/Discharge deeds if any"]
    qfive_list = ["RTC Old (From 1964 to 2000)", "RTC New (From 2001 to 2025)", "EC Old  (From 1964 to 2000)", "EC New (From 2001 to 2025)", "Mutation Entry (ME) Old ( From 1964 to 2000)","Mutation Record (MR) New (From 2001to 2025)","Akaraband","Tippani","PT Sheet if available"]
    qsix_list = ["Local Legal scrutiny-1", "Legal -1 clearance"]
    qseven_list = ["Submission to Group Legal"]
    qeight_list = ["Legal-2 clearance"]
    qnine_list = ["Deed registration  Date"]

    missing_rows_qthree = df[df[qthree_list].isnull().any(axis=1)]
    missing_rows_qfour = df[df[qfour_list].isnull().any(axis=1)]
    missing_rows_qfive = df[df[qfive_list].isnull().any(axis=1)]
    missing_rows_qsix = df[df[qsix_list].isnull().any(axis=1)]
    missing_rows_qseven = df[df[qseven_list].isnull().any(axis=1)]
    missing_rows_qeight = df[df[qeight_list].isnull().any(axis=1)]
    missing_rows_qnine = df[df[qnine_list].isnull().any(axis=1)]

    identifier_column_list = ["Location No.","Land Aggregator","Land Owner Name","Village","Survey Nos","Land Type","Acquisition Type","Land Area acre"]
    smaller_list = ["Location No.","Land Aggregator"]
    Quest3_list = identifier_column_list + qthree_list
    Quest3a_list = smaller_list + qthree_list
    Quest4_list = identifier_column_list + qfour_list
    Quest5_list = identifier_column_list + qfive_list
    Quest6_list = identifier_column_list + qsix_list
    Quest7_list = identifier_column_list + qseven_list
    Quest8_list = identifier_column_list + qeight_list
    Quest9_list = identifier_column_list + qnine_list

    col4_rename_dict = {"KYC (Aadhar, PAN, Bank Pass Book) from all legal heirs":"KYC",
                       "Death Certificate if applicable":"Death certificate",
                       "NOC from Bank/ Society":"NOC",
                        "Old sale deed, Mortgage/Discharge deeds if any":"Deeds"}

    col5_rename_dict = {"RTC Old (From 1964 to 2000)":"RTC Old",
                       "RTC New (From 2001 to 2025)":"RTC New",
                       "EC Old  (From 1964 to 2000)":"EC Old",
                        "EC New (From 2001 to 2025)":"EC New",
                       "Mutation Entry (ME) Old ( From 1964 to 2000)":"Mutn Entry Old",
                        "Mutation Record (MR) New (From 2001to 2025)":"Mutn Record New",
                        "PT Sheet if available":"PT Sheet"}

    Question3 = "No of Location land owners not identified - Details"
    Question3a = "No of Location land owners not identified with land aggregator"
    Question4 = "No of location land ownership documents not collected"
    Question5 = "No of locations revenue documents not collected"
    Question6 = "No of legal dd not completed"
    Question7 = "No of location documents not given for legal clearance for NTPC "
    Question8 = "Documents not cleared by NTPC for registration"
    Question9 = "Registration not completed"

    question_ans_list = [(Question3,missing_rows_qthree[Quest3_list]),
                         (Question3a,missing_rows_qthree[Quest3a_list]),
                        (Question4,missing_rows_qfour[Quest4_list].rename(columns=col4_rename_dict)),
                        (Question5,missing_rows_qfive[Quest5_list].rename(columns=col5_rename_dict)),
                        (Question6,missing_rows_qsix[Quest6_list]),
                        (Question7,missing_rows_qseven[Quest7_list]),
                        (Question8,missing_rows_qeight[Quest8_list]),
                        (Question9,missing_rows_qnine[Quest9_list])]

    doc = SimpleDocTemplate(output_path, pagesize=landscape(A4))
    styles = getSampleStyleSheet()
    story = []

    for q_text,answer_df in question_ans_list:
        story.append(Paragraph(f"<b>Q: {q_text}</b>", styles["Heading3"]))
        story.append(Spacer(1, 6))

        if not answer_df.empty:
            df_display = answer_df.astype(str).replace("nan", "")
            data = [answer_df.columns.tolist()] + df_display.values.tolist()
            table = Table(data, colWidths = 70, repeatRows = 1)
            
            style = TableStyle([
                ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
                ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
                ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
                ('FONTSIZE', (0, 0), (-1, -1), 8),
                ('BOTTOMPADDING', (0, 0), (-1, 0), 6),
                ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
                ('GRID', (0, 0), (-1, -1), 0.5, colors.black),
            ])

            for row_idx in range(answer_df.shape[0]):
                for col_idx in range(answer_df.shape[1]):
                    if pd.isna(answer_df.iat[row_idx, col_idx]):
                        style.add('BACKGROUND', (col_idx, row_idx+1), (col_idx, row_idx+1), colors.lightcoral)

            table.setStyle(style)
            story.append(table)
        else:
            story.append(Paragraph("No matching records found.", styles["Normal"]))
        story.append(Spacer(1, 12))
    doc.build(story)

# --- Routes ---
@app.route('/')
def home():
    return redirect(url_for('merger'))

@app.route('/merger', methods=['GET', 'POST'])
def merger():
    if request.method == 'POST':
        if 'file1' not in request.files or 'file2' not in request.files:
            flash('No file part')
            return redirect(request.url)
        file1 = request.files['file1']
        file2 = request.files['file2']
        output_filename = request.form.get('output_filename', 'merged_output.xlsx')
        if not output_filename.endswith('.xlsx'):
            output_filename += '.xlsx'

        if file1.filename == '' or file2.filename == '':
            flash('No selected file')
            return redirect(request.url)
        if file1 and file2:
            filename1 = secure_filename(file1.filename)
            filename2 = secure_filename(file2.filename)
            file1_path = os.path.join(app.config['UPLOAD_FOLDER'], filename1)
            file2_path = os.path.join(app.config['UPLOAD_FOLDER'], filename2)
            file1.save(file1_path)
            file2.save(file2_path)
            
            output_path = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)

            update_excel_file(file1_path, file2_path, output_path)
            return redirect(url_for('download_file', filename=output_filename))

    return render_template('merger.html', active_tab='merger')

@app.route('/reporter', methods=['GET', 'POST'])
def reporter():
    if request.method == 'POST':
        if 'file' not in request.files:
            flash('No file part')
            return redirect(request.url)
        file = request.files['file']
        if file.filename == '':
            flash('No selected file')
            return redirect(request.url)
        if file:
            filename = secure_filename(file.filename)
            filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(filepath)
            return render_template('reporter.html', active_tab='reporter', filename=filename)
    return render_template('reporter.html', active_tab='reporter')

@app.route('/uploads/<filename>')
def download_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename, as_attachment=True)

@app.route('/generate_identified/<filename>')
def generate_identified(filename):
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    output_path = os.path.join(app.config['REPORTS_FOLDER'], 'identified_report.pdf')
    generate_identified_report(filepath, output_path)
    return send_from_directory(app.config['REPORTS_FOLDER'], 'identified_report.pdf', as_attachment=True)

@app.route('/generate_not_identified/<filename>')
def generate_not_identified(filename):
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    output_path = os.path.join(app.config['REPORTS_FOLDER'], 'not_identified_report.pdf')
    generate_not_identified_report(filepath, output_path)
    return send_from_directory(app.config['REPORTS_FOLDER'], 'not_identified_report.pdf', as_attachment=True)

if __name__ == '__main__':
    app.run(debug=True)

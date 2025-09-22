import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import nsdecls
from docx.oxml import parse_xml
import pandas as pd
from datetime import datetime
import io
import tempfile
import os
import logging
import matplotlib.pyplot as plt
import numpy as np
from contextlib import contextmanager

# ======================
# Logging / Config
# ======================
logging.basicConfig(level=logging.DEBUG)
logger = logging.getLogger(__name__)

OUTPUT_DIR = "pqr_output"

# ======================
# Helpers (formatting)
# ======================
def is_number(x):
    import numpy as _np
    return isinstance(x, (int, float, _np.floating))

def is_int_like(x):
    import numpy as _np
    return isinstance(x, (int, _np.integer)) or (isinstance(x, float) and float(x).is_integer())

def fmt2(x, default="N/A"):
    if x is None:
        return default
    try:
        if isinstance(x, float) and np.isnan(x):
            return default
    except Exception:
        pass
    return f"{float(x):.2f}" if is_number(x) else str(x)

def fmt_cell(value, col_name=None):
    """Smart Word cell formatting."""
    if value is None:
        return ""
    if isinstance(value, float) and not np.isfinite(value):
        return ""

    count_cols = {
        "Batches Manufactured", "Batches Released", "Batches Pending Release",
        "Number of Deviations", "Number of OOS", "Number of Batches Received",
        "Number of Pending Release"
    }
    meas_cols = {
        "Assay (%)", "Impurity (%)", "LOD", "BD", "DR", "HARDNESS", "THICKNESS",
        "RSTD", "Cp value", "CPUvalue", "CPLvalue", "Cpk value"
    }

    if col_name in count_cols:
        try:
            return str(int(round(float(value))))
        except Exception:
            return str(value)

    if col_name in meas_cols:
        try:
            return f"{float(value):.2f}"
        except Exception:
            return str(value)

    if is_int_like(value):
        return str(int(float(value)))
    if is_number(value):
        return f"{float(value):.3f}"
    return str(value)

# Helpers (columns & cleaning)
ALIASES = {
    'Assay (%)': ['Assay (%)', 'Assay %', 'Assay(%)', 'Assay', 'ASSAY'],
    'LOD':       ['LOD', 'Loss on Drying', 'L.O.D'],
    'BD':        ['BD', 'Blend Uniformity', 'BlendUniformity'],
    'DR':        ['DR', 'Dissolution', 'Dissolution (%)'],
    'HARDNESS':  ['HARDNESS', 'Hardness'],
    'THICKNESS': ['THICKNESS', 'Thickness'],
}

def find_col(df, names):
    """Find a real column in df matching any of the alias names (case/space tolerant)."""
    if df is not None and len(df.columns) > 0:
        cols = {str(c).strip().lower(): c for c in df.columns}
        for n in names:
            k = n.strip().lower()
            if k in cols:
                return cols[k]
        for c in df.columns:
            lc = str(c).strip().lower().replace(' ', '')
            for n in names:
                if n and n.strip():
                    if n.strip().lower().replace(' ', '') in lc:
                        return c
    return None

def clean_numeric_series(series_like):
    """Turn a pandas Series into a clean numeric float series (strip %, commas, junk)."""
    if series_like is None:
        return pd.Series(dtype=float)
    s = pd.Series(series_like).replace('', np.nan).dropna().astype(str)
    s = s.str.replace('%', '', regex=False).str.replace(',', '.', regex=False)
    s = s.str.replace(r'[^0-9+\-\.eE]', '', regex=True)
    s = pd.to_numeric(s, errors='coerce').dropna()
    return s

def normalize_param(name):
    """Map any noisy label into our canonical keys used in spec_limits/stats."""
    n = str(name).strip().lower().replace(' ', '')
    if 'assay' in n:
        return 'Assay (%)'
    if 'lod' in n or 'lossondrying' in n or 'l.o.d' in n:
        return 'LOD'
    if n == 'bd' or 'blenduniformity' in n:
        return 'BD'
    if n == 'dr' or 'dissolution' in n:
        return 'DR'
    if 'hardness' in n:
        return 'HARDNESS'
    if 'thickness' in n:
        return 'THICKNESS'
    return name

# IO / Template / UI helpers
def load_data(file):
    """Load and validate Excel data from multiple sheets."""
    try:
        file_extension = file.name.split('.')[-1].lower()
        if file_extension not in ['xls', 'xlsx']:
            error_msg = f"Unsupported file type: {file_extension}. Please upload an Excel file."
            logger.error(error_msg)
            return None, error_msg

        xl = pd.read_excel(file, sheet_name=None)
        sheets = {}
        for sheet_name, df in xl.items():
            if df.empty:
                logger.warning(f"Sheet {sheet_name} is empty.")
                continue
            df = df.apply(lambda x: x.str.strip() if x.dtype == "object" else x)
            df = df.fillna('')
            sheets[sheet_name] = df

        if not sheets:
            error_msg = "No valid data found in any sheet."
            logger.error(error_msg)
            return None, error_msg

        required_columns = ['Batch No.', 'Material Name', 'Material No.']
        batches_df = sheets.get('Batches Manufactured')
        if batches_df is None:
            error_msg = "Sheet 'Batches Manufactured' not found."
            logger.error(error_msg)
            return None, error_msg

        missing_columns = [col for col in required_columns if col not in batches_df.columns]
        if missing_columns:
            error_msg = f"Missing required columns in 'Batches Manufactured': {', '.join(missing_columns)}"
            logger.error(error_msg)
            return None, error_msg

        return sheets, None
    except Exception as e:
        error_msg = f"Error loading file: {str(e)}"
        logger.error(error_msg)
        return None, error_msg

def extract_product_details(sheets):
    try:
        df = sheets.get('Batches Manufactured')
        if df is None:
            raise ValueError("Batches Manufactured sheet not found.")
        product_name = df['Material Name'].iloc[0] if 'Material Name' in df.columns and not df['Material Name'].empty else "Paracetamol"
        material_no = df['Material No.'].iloc[0] if 'Material No.' in df.columns and not df['Material No.'].empty else "MAT001"
        dosage_strength = "500mg"
        dosage_form = "Tablet"
        if '500mg' in str(product_name):
            dosage_strength = '500mg'
        elif '250mg' in str(product_name):
            dosage_strength = '250mg'
        return {
            'product_name': product_name,
            'material_no': material_no,
            'dosage_strength': dosage_strength,
            'dosage_form': dosage_form,
            'marketing_auth_number': "MA-2024-001",
            'review_period': "01/01/2024 - 31/12/2024",
            'current_review_date': datetime.now().strftime("%d/%m/%Y"),
            'prepared_by': "Quality Assurance Department"
        }
    except Exception as e:
        logger.error(f"Error extracting product details: {str(e)}")
        return {
            'product_name': "Paracetamol",
            'material_no': "MAT001",
            'dosage_strength': "500mg",
            'dosage_form': 'Tablet',
            'marketing_auth_number': "MA-2024-001",
            'review_period': "01/01/2024 - 31/12/2024",
            'current_review_date': datetime.now().strftime("%d/%m/%Y"),
            'prepared_by': "Quality Assurance Department"
        }

# Stats / Capability
def calculate_summary_stats(sheets):
    try:
        df_batches = sheets.get('Batches Manufactured')
        if df_batches is None:
            raise ValueError("Batches Manufactured sheet not found.")

        total_batches = len(df_batches)
        released_series = df_batches.get('Batches Released', pd.Series(dtype=object)).replace(['No', '1-REJ', ''], 0)
        released_series = pd.to_numeric(released_series, errors='coerce').fillna(0)
        released_batches = released_series.astype(int).sum()

        pending_series = df_batches.get('Batches Pending Release', pd.Series(dtype=object)).replace('', 0)
        pending_series = pd.to_numeric(pending_series, errors='coerce').fillna(0)
        pending_batches = pending_series.astype(int).sum()

        rejected_batches = df_batches[df_batches.get('Batches Released', '') == '1-REJ'].shape[0]

        oos_df = sheets.get('OOS', pd.DataFrame())
        oos_count = oos_df['Number of OOS'].replace('', 0).astype(int).sum() if 'Number of OOS' in oos_df.columns else 0

        deviations_df = sheets.get(' 6.1 Deviations', pd.DataFrame())
        if 'Critically (Critical/ Non-critical)' in deviations_df.columns:
            critical_deviations = deviations_df[deviations_df['Critically (Critical/ Non-critical)'] == 'Critical'].shape[0]
        else:
            critical_deviations = 0

        # Fixed spec limits
        spec_limits = {
            'Assay (%)': {'LSL': 98.0, 'USL': 102.0},
            'LOD':       {'LSL': 0.0,  'USL': 2.0},
            'BD':        {'LSL': 0.4,  'USL': 0.7},
            'DR':        {'LSL': 80.0, 'USL': 100.0},
            'HARDNESS':  {'LSL': 4.0,  'USL': 8.0},
            'THICKNESS': {'LSL': 3.0,  'USL': 4.0}
        }

        cp_values, cpk_values, cpu_values, cpl_values, rstd_values, stats_by_param = {}, {}, {}, {}, {}, {}
        col_used_map = {}

        for canonical, limits in spec_limits.items():
            col = find_col(df_batches, ALIASES.get(canonical, [canonical]))
            if not col:
                logger.warning(f"{canonical} not found under any alias.")
                stats_by_param[canonical] = {'min': np.nan, 'max': np.nan, 'average': np.nan}
                continue

            col_used_map[canonical] = col
            data = clean_numeric_series(df_batches[col])

            if not data.empty and len(data) > 1:
                mean = data.mean()
                std = data.std(ddof=1)
                min_val = data.min()
                max_val = data.max()

                if std and std != 0:
                    # Calculate RSTD = (STD / MEAN) * 100
                    rstd = (std / mean) * 100 if mean != 0 else np.nan
                    # Calculate CP = (USL - LSL) / (6 * STD)
                    cp = (limits['USL'] - limits['LSL']) / (6 * std)
                    # Calculate CPU = (USL - MEAN) / (3 * STD)
                    cpu = (limits['USL'] - mean) / (3 * std)
                    # Calculate CPL = (MEAN - LSL) / (3 * STD)
                    cpl = (mean - limits['LSL']) / (3 * std)
                    # Calculate CPK = min(CPU, CPL)
                    cpk = min(cpu, cpl)

                    rstd_values[canonical] = rstd
                    cp_values[canonical] = cp
                    cpu_values[canonical] = cpu
                    cpl_values[canonical] = cpl
                    cpk_values[canonical] = cpk
                else:
                    logger.warning(f"Std=0 for {canonical}, skip RSTD/Cp/Cpu/Cpl/Cpk.")

                stats_by_param[canonical] = {'min': min_val, 'max': max_val, 'average': mean}
            else:
                logger.warning(f"No valid numeric data for {canonical}.")
                stats_by_param[canonical] = {'min': np.nan, 'max': np.nan, 'average': np.nan}

        process_status = "Well Controlled" if any(cpk > 1.33 for cpk in cpk_values.values()) else "Moderately Controlled"

        return {
            'total_batches': total_batches,
            'released_batches': released_batches,
            'pending_batches': pending_batches,
            'rejected_batches': rejected_batches,
            'oos_count': oos_count,
            'critical_deviations': critical_deviations,
            'rstd_values': rstd_values,
            'cp_values': cp_values,
            'cpu_values': cpu_values,
            'cpl_values': cpl_values,
            'cpk_values': cpk_values,
            'stats_by_param': stats_by_param,
            'process_status': process_status,
            'spec_limits': spec_limits,
            'col_used_map': col_used_map,
        }
    except Exception as e:
        logger.error(f"Error calculating summary stats: {str(e)}")
        return {
            'total_batches': 0, 'released_batches': 0, 'pending_batches': 0, 'rejected_batches': 0,
            'oos_count': 0, 'critical_deviations': 0, 
            'rstd_values': {}, 'cp_values': {}, 'cpu_values': {}, 'cpl_values': {}, 'cpk_values': {},
            'stats_by_param': {}, 'process_status': "Unknown", 'spec_limits': {}, 'col_used_map': {},
        }

# Charts
def create_batch_status_chart(sheets, save_path):
    try:
        stats = calculate_summary_stats(sheets)
        labels = ['Manufactured', 'Released', 'Pending', 'Rejected']
        values = [stats['total_batches'], stats['released_batches'], stats['pending_batches'], stats['rejected_batches']]
        plt.figure(figsize=(8, 5))
        plt.bar(labels, values)
        plt.title('Batch Status Overview')
        plt.ylabel('Number of Batches')
        plt.grid(axis='y', linestyle='--', alpha=0.7)
        plt.tight_layout()
        plt.savefig(save_path, dpi=300)
        plt.close()
        return True
    except Exception as e:
        logger.warning(f"Error creating batch status chart: {str(e)}")
        return False

def create_control_chart(df, parameter, save_path, lsl=None, usl=None):
    try:
        col = find_col(df, ALIASES.get(parameter, [parameter]))
        if not col:
            logger.warning(f"Control chart: column for {parameter} not found.")
            return False

        data = clean_numeric_series(df[col]).iloc[:30]
        if data.empty or not np.isfinite(data).all():
            logger.warning(f"No valid numeric data for {parameter} control chart.")
            return False

        mean = data.mean()
        std = data.std(ddof=1)
        ucl = mean + 3 * std
        lcl = mean - 3 * std

        plt.figure(figsize=(10, 6))
        plt.plot(range(1, len(data) + 1), data.values, marker='o', linestyle='-', label=parameter)
        plt.axhline(mean, linestyle='--', label='Mean')
        plt.axhline(ucl, linestyle='--', label='UCL')
        plt.axhline(lcl, linestyle='--', label='LCL')
        if lsl is not None:
            plt.axhline(lsl, linestyle=':', label='LSL')
        if usl is not None:
            plt.axhline(usl, linestyle=':', label='USL')
        plt.title(f'Control Chart for {parameter} (First 30 Batches)')
        plt.xlabel('Batch Index')
        plt.ylabel(parameter)
        plt.legend()
        plt.grid(True, linestyle='--', alpha=0.7)
        plt.tight_layout()
        plt.savefig(save_path, dpi=300)
        plt.close()
        return True
    except Exception as e:
        logger.warning(f"Error creating control chart for {parameter}: {str(e)}")
        return False

# DOCX utilities
def set_table_header_bg_color(row, color):
    try:
        for cell in row.cells:
            shading_elm = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color}"/>')
            cell._tc.get_or_add_tcPr().append(shading_elm)
    except Exception as e:
        logger.warning(f"Error setting table header background: {str(e)}")

def fill_table_safely(table, start_row, data_list, headers=None, stats=None):
    try:
        if not table or len(table.rows) < start_row:
            st.warning(f"Table has insufficient rows (has {len(table.rows)} rows, needs at least {start_row}).")
            return
        current_row_count = len(table.rows) - start_row
        required_rows = len(data_list)
        if current_row_count < required_rows:
            for _ in range(required_rows - current_row_count):
                table.add_row()
        for row_idx, row_data in enumerate(data_list, start=start_row):
            if row_idx < len(table.rows):
                row_cells = table.rows[row_idx].cells
                for i, value in enumerate(row_data):
                    if i < len(row_cells):
                        col_name = headers[i] if headers and i < len(headers) else None
                        if isinstance(value, pd.Timestamp):
                            row_cells[i].text = value.strftime("%Y-%m-%d")
                        else:
                            row_cells[i].text = fmt_cell(value, col_name=col_name)
    except Exception as e:
        logger.error(f"Error filling table: {str(e)}")
        st.error(f"Error filling table: {str(e)}")

def fill_product_details(table, product_info, prepared_by, reviewed_by, approved_by):
    try:
        current_date = datetime.now().strftime("%d/%m/%Y")
        product_str = f"{product_info['product_name']} {product_info['dosage_strength']} {product_info['dosage_form']}"
        if len(table.rows) > 0 and len(table.rows[0].cells) > 1:
            table.rows[0].cells[1].text = product_str
        if len(table.rows) > 1 and len(table.rows[1].cells) > 1:
            table.rows[1].cells[1].text = f"{product_info['material_no']}\n{product_info['review_period']}"
        if len(table.rows) > 2 and len(table.rows[2].cells) > 2:
            table.rows[2].cells[1].text = prepared_by
            table.rows[2].cells[2].text = current_date
        if len(table.rows) > 3 and len(table.rows[3].cells) > 2:
            table.rows[3].cells[1].text = reviewed_by
            table.rows[3].cells[2].text = current_date
        if len(table.rows) > 4 and len(table.rows[4].cells) > 2:
            table.rows[4].cells[1].text = approved_by
            table.rows[4].cells[2].text = current_date
        return f"PQR_{product_info['material_no']}_{datetime.now().year}", product_info['review_period']
    except Exception as e:
        logger.warning(f"Error filling product details: {str(e)}")
        st.warning(f"Error filling product details: {str(e)}")
        return "", product_info['review_period']

def set_document_header(doc, product_header, period_str):
    try:
        header_text = f"{product_header}\nPeriod: {period_str}"
        for section in doc.sections:
            header = section.header
            for paragraph in list(header.paragraphs):
                paragraph._element.getparent().remove(paragraph._element)
            paragraph = header.add_paragraph(header_text)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = paragraph.runs[0]
            run.font.size = Pt(12)
            run.font.bold = True
    except Exception as e:
        logger.warning(f"Error setting document header: {str(e)}")
        st.warning(f"Error setting document header: {str(e)}")

def replace_placeholders(doc, replacements):
    try:
        for paragraph in doc.paragraphs:
            for key, value in replacements.items():
                if key in paragraph.text:
                    paragraph.text = paragraph.text.replace(key, value)
    except Exception as e:
        logger.warning(f"Error replacing placeholders: {str(e)}")
        st.warning(f"Error replacing placeholders: {str(e)}")

def add_heading_safely(doc, text, level):
    try:
        return doc.add_heading(text, level=level)
    except Exception:
        paragraph = doc.add_paragraph(text)
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = paragraph.runs[0]
        run.font.bold = True
        run.font.size = Pt(max(10, 18 - 2 * level))
        return paragraph

def add_bullet_list_safely(doc, items):
    try:
        if 'List Bullet' in [s.name for s in doc.styles]:
            for item in items:
                doc.add_paragraph(item, style='List Bullet')
        else:
            for item in items:
                paragraph = doc.add_paragraph(f"• {item}")
                paragraph.paragraph_format.left_indent = Inches(0.5)
                paragraph.paragraph_format.first_line_indent = Inches(-0.25)
    except Exception as e:
        for item in items:
            paragraph = doc.add_paragraph(f"• {item}")
            paragraph.paragraph_format.left_indent = Inches(0.5)
            paragraph.paragraph_format.first_line_indent = Inches(-0.25)

# Narrative / Report
def generate_narrative_sections(doc, sheets, product_info, period_str):
    try:
        stats = calculate_summary_stats(sheets)
        current_year = datetime.now().year
        process_df = sheets.get('IPC-data', pd.DataFrame())

        oos_count = stats['oos_count']
        process_stages = process_df['Stage of the process(Granulation)'].unique().tolist() if 'Stage of the process(Granulation)' in process_df.columns else ['Granulation', 'Lubrication', 'Compression', 'Coating']

        replacements = {
            '[Product Name Dosage Strength Dosage Form]': f"{product_info['product_name']} {product_info['dosage_strength']} {product_info['dosage_form']}",
            'N PQR_XXX_YYYY': f"PQR_{product_info['material_no']}_{current_year}",
            'Period: DD/MM/YYYY - DD/MM/YYYY': f"Period: {period_str}"
        }
        replace_placeholders(doc, replacements)

        for paragraph in doc.paragraphs:
            if paragraph.text.startswith('[Only applicable for subsequent version'):
                paragraph.text = "No corrections applicable for this version."
            if paragraph.text.startswith('[Provide a short synopsis'):
                paragraph.text = (
                    f"This Product Quality Review covers {product_info['product_name']} manufactured at Unknown Site "
                    f"during the period {period_str}. The product is a {product_info['dosage_form']} formulation with a shelf life of 36 months."
                )
            if paragraph.text.startswith('[Rationale why the review period'):
                paragraph.text = "The review period is standard (12 months) with no deviations."
            if paragraph.text.startswith('[Summarize the outcome'):
                cp_text = ', '.join(f"{p}: Cp={fmt2(v)}" for p, v in stats['cp_values'].items())
                cpk_text = ', '.join(f"{p}: Cpk={fmt2(v)}" for p, v in stats['cpk_values'].items())
                rstd_text = ', '.join(f"{p}: RSTD={fmt2(v)}" for p, v in stats['rstd_values'].items())
                cpu_text = ', '.join(f"{p}: CPU={fmt2(v)}" for p, v in stats['cpu_values'].items())
                cpl_text = ', '.join(f"{p}: CPL={fmt2(v)}" for p, v in stats['cpl_values'].items())
                spec_text = ', '.join(f"{p} LSL={lim['LSL']}, USL={lim['USL']}" for p, lim in stats['spec_limits'].items())
                paragraph.text = (
                    f"During {period_str}, {stats['total_batches']} batches were manufactured. "
                    f"{stats['released_batches']} were approved, {stats['pending_batches']} are pending, "
                    f"and {stats['rejected_batches']} were rejected. {oos_count} OOS results and "
                    f"{stats['critical_deviations']} critical deviations were reported. "
                )
            if paragraph.text.startswith('[This section is a summary on quality'):
                paragraph.text = "Raw materials met specifications; no failed audits."
            if paragraph.text.startswith('[Comment on the overall performance'):
                paragraph.text = "Microbiological data showed no contamination."
            if paragraph.text.startswith('[Provide a visual trending'):
                paragraph.text = "Trends for key parameters remained within control, with any OOS investigated and addressed."
            if paragraph.text.startswith('[Describe all critical in-process'):
                paragraph.text = "All critical in-process controls and finished product results met acceptance criteria; any deviations were investigated and addressed."
            if paragraph.text.startswith('[All validation activities'):
                paragraph.text = "All validation activities were completed successfully."
            if paragraph.text.startswith('[The review of the site documentation'):
                paragraph.text = "Site documentation aligns with registration dossiers; identified gaps are being remediated."
            if paragraph.text.startswith('[Perform a visual examination'):
                paragraph.text = "No visual examination of retain samples was required."
            if paragraph.text.startswith('[Provide a statement on the success'):
                paragraph.text = "Corrective actions improved process stability."
            if paragraph.text.startswith('[Evaluate all datas as a whole'):
                paragraph.text = (
                    f"Data indicates a {stats['process_status'].lower()} process. Recommendations include continued monitoring "
                    f"and potential revalidation if trends deviate."
                )
    except Exception as e:
        logger.warning(f"Error generating narrative sections: {str(e)}")
        st.warning(f"Error generating narrative sections: {str(e)}")

def debug_table_headers(doc):
    for i, table in enumerate(doc.tables):
        try:
            headers = [cell.text.strip() for cell in table.rows[0].cells]
            logger.info(f"Table {i}: {headers}")
        except:
            logger.warning(f"Table {i} has no rows or cells.")

@contextmanager
def display_logs():
    log_stream = io.StringIO()
    handler = logging.StreamHandler(log_stream)
    logger.addHandler(handler)
    logger.setLevel(logging.WARNING)
    try:
        yield
    finally:
        logger.handlers.remove(handler)
        log_stream.seek(0)
        logs = log_stream.getvalue()
        if logs:
            st.warning("Log Messages:\n" + logs)

# Build Report
def generate_pqr_report(template_bytes, sheets, prepared_by, reviewed_by, approved_by, material_no=None):
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
            tmp.write(template_bytes)
            tmp_path = tmp.name

        doc = Document(tmp_path)
        debug_table_headers(doc)

        if not doc.tables:
            st.error("Template has no tables.")
            os.unlink(tmp_path)
            return None

        batches_df = sheets.get('Batches Manufactured')
        if batches_df is None:
            st.error("Batches Manufactured sheet not found.")
            os.unlink(tmp_path)
            return None

        if material_no:
            if material_no not in batches_df['Material No.'].values:
                st.error(f"Material number {material_no} not found.")
                os.unlink(tmp_path)
                return None
            quality_data = {}
            for sheet_name, df in sheets.items():
                if 'Material No.' in df.columns:
                    quality_data[sheet_name] = df[df['Material No.'] == material_no].copy()
                else:
                    quality_data[sheet_name] = df.copy()
        else:
            quality_data = sheets.copy()

        if not quality_data['Batches Manufactured'].shape[0]:
            st.error("No data available after filtering.")
            os.unlink(tmp_path)
            return None

        product_info = extract_product_details(quality_data)
        stats = calculate_summary_stats(quality_data)

        # Header table + header text
        if doc.tables:
            product_header, period_str = fill_product_details(doc.tables[0], product_info, prepared_by, reviewed_by, approved_by)
            set_table_header_bg_color(doc.tables[0].rows[0], "D3D3D3")
        else:
            product_header, period_str = "", product_info['review_period']

        generate_narrative_sections(doc, quality_data, product_info, period_str)

        # Charts
        os.makedirs(OUTPUT_DIR, exist_ok=True)
        chart_path = os.path.join(OUTPUT_DIR, "batch_status_chart.png")
        if create_batch_status_chart(quality_data, chart_path):
            doc.add_picture(chart_path, width=Inches(6))
            doc.add_paragraph()

        assay_chart_path = os.path.join(OUTPUT_DIR, "assay_control_chart.png")
        assay_lsl = stats['spec_limits'].get('Assay (%)', {}).get('LSL', 98.0)
        assay_usl = stats['spec_limits'].get('Assay (%)', {}).get('USL', 102.0)
        if create_control_chart(quality_data['Batches Manufactured'], 'Assay (%)', assay_chart_path, lsl=assay_lsl, usl=assay_usl):
            doc.add_picture(assay_chart_path, width=Inches(6))

        # Record limits per table index in template
        table_record_limits = {
            1: 1,  2: 5,  3: 6,  4: 6,  5: 6,
            6: 5,  7: 2,  8: 3,  9: 4, 10: 3,
            11: 6, 12: 6, 13: 6, 14: 6, 15: 6,
            16: 4, 17: 2, 18: 0, 19: 5, 20: 5,
            21: 2, 22: 3, 23: 4, 24: 4, 25: 4,
            26: 4, 27: 5, 28: 5, 29: 5, 30: 5,
            31: 2, 32: 0, 33: 0, 34: 0, 35: 2,
        }

        # Helper: normalized lookups
        def stat_cells_for_param(stats_obj, raw_name):
            p = normalize_param(raw_name)
            s = stats_obj['stats_by_param'].get(p, {})
            rstd = stats_obj['rstd_values'].get(p, 'N/A')
            cp = stats_obj['cp_values'].get(p, 'N/A')
            cpu = stats_obj['cpu_values'].get(p, 'N/A')
            cpl = stats_obj['cpl_values'].get(p, 'N/A')
            cpk = stats_obj['cpk_values'].get(p, 'N/A')
            return s, rstd, cp, cpu, cpl, cpk, p

        table_sections = [
            # 1) Batches Manufactured
            (1, "Batches Manufactured", (
                ['Material Name', 'Material No.', 'Batches Manufactured', 'Batches Released', 'Batches Pending Release'],
                lambda df: [
                    df['Material Name'].iloc[0] if not df['Material Name'].empty else 'Unknown',
                    df['Material No.'].iloc[0] if not df['Material No.'].empty else 'Unknown',
                    len(df),
                    pd.to_numeric(df.get('Batches Released', pd.Series(dtype=object)).replace(['No', '1-REJ', ''], 0), errors='coerce').fillna(0).astype(int).sum(),
                    pd.to_numeric(df.get('Batches Pending Release', pd.Series(dtype=object)).replace('', 0), errors='coerce').fillna(0).astype(int).sum()
                ]
            ), 'Batches Manufactured'),

            # 2) Rework or Reprocessing
            (2, "Rework or Reprocessing", (
                ['Material Name', 'Batch No.', 'Description of the Rework/ Reprocess Operation', 'Procedure Reference', 'Deviation Reference'],
                lambda row: [
                    row.get('Material Name (Rework)', ''),
                    row.get('Batch No. (Rework)', ''),
                    row.get('Rework Description', ''),
                    row.get('Procedure Reference', ''),
                    row.get('Deviation Reference', '')
                ]
            ), 'Rework or Reprocessing'),

            # 3) Starting Material New Sources
            (3, "Starting Material New Sources", (
                ['Material Name', 'Material No.', 'Manufacturer Name', 'Approved Status'],
                lambda row: [
                    row.get('Raw Material Name', ''),
                    row.get('Raw Material No.', ''),
                    row.get('Manufacturer Name (Raw Materials)', ''),
                    row.get('Approved Status (Raw Materials)', '')
                ]
            ), 'New Sources'),

            # 4) Raw Material Received
            (4, "Raw Material Received", (
                ['Material Name', 'Material No.', 'Manufacturer Name', 'Manufacturer Status', 'Number of Batches Received', 'Number of Batches Released', 'Number of Pending Release'],
                lambda row: [
                    row.get('Raw Material Name', ''),
                    row.get('Raw Material No.', ''),
                    row.get('Manufacturer Name (Raw Materials)', ''),
                    row.get('Approved Status (Raw Materials)', 'Approved'),
                    row.get('Number of Batches Received', 0),
                    row.get('Number of Batches Released', 0),
                    row.get('Number of Pending Release', 0)
                ]
            ), 'New Sources'),

            # 5) Testing Monographs
            (5, "Testing Monographs", (
                ['Material Name', 'Material No.', 'Document Code', 'Implementation Date'],
                lambda row: [
                    row.get('Material Name (Monograph)', ''),
                    row.get('Material No. (Monograph)', ''),
                    row.get('Document Code', ''),
                    (pd.to_datetime(row.get('Implementation Date', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Implementation Date', ''), errors='coerce'))
                     else '')
                ]
            ), 'Testing Monographs'),

            # 6) IPC Results (Granulation)
            (6, "IPC Results (Granulation)", (
                ['Stage of the process(Granulation)', 'Critical Parameter', 'Test', 'Acceptance Criteria', 'Actual Results', 'Remark'],
                lambda row: [
                    row.get('Stage of the process(Granulation)', ''),
                    row.get('Critical Parameter(Granulation)', ''),
                    row.get('Test(Granulation)', ''),
                    row.get('Acceptance Criteria(Granulation)', ''),
                    row.get('Actual Results(Granulation)', ''),
                    row.get('Remark', '')
                ]
            ), 'IPC-data'),

            # 7) IPC Results (Drying)
            (7, "IPC Results (Drying)", (
                ['Stage of the process(Drying)', 'Critical Parameter', 'Test', 'Acceptance Criteria', 'Actual Results', 'Remark'],
                lambda row: [
                    row.get('Stage of the process(Drying)', ''),
                    row.get('Critical Parameter(Drying)', ''),
                    row.get('Test(Drying)', ''),
                    row.get('Acceptance Criteria(Drying)', ''),
                    row.get('Actual Results(Drying)', ''),
                    row.get('Remark', '')
                ]
            ), 'IPC-data'),

            # 8) IPC Results (Lubrication)
            (8, "IPC Results (Lubrication)", (
                ['Stage of the process(Lubrication)', 'Critical Parameter', 'Test', 'Acceptance Criteria', 'Actual Results', 'Remark'],
                lambda row: [
                    row.get('Stage of the process(Lubrication)', ''),
                    row.get('Critical Parameter(Lubrication)', ''),
                    row.get('Test(Lubrication)', ''),
                    row.get('Acceptance Criteria(Lubrication)', ''),
                    row.get('Actual Results(Lubrication)', ''),
                    row.get('Remark', '')
                ]
            ), 'IPC-data'),

            # 9) IPC Results (Compression)
            (9, "IPC Results (Compression)", (
                ['Stage of the process(Compression)', 'Critical Parameter', 'Test', 'Acceptance Criteria', 'Actual Results', 'Remark'],
                lambda row: [
                    row.get('Stage of the process(Compression)', ''),
                    row.get('Critical Parameter(Compression)', ''),
                    row.get('Test(Compression)', ''),
                    row.get('Acceptance Criteria(Compression)', ''),
                    row.get('Actual Results(Compression)', ''),
                    row.get('Remark', '')
                ]
            ), 'IPC-data'),

            # 10) IPC Results (Coating)
            (10, "IPC Results (Coating)", (
                ['Stage of the process(Coating)', 'Critical Parameter', 'Test', 'Acceptance Criteria', 'Actual Results', 'Remark'],
                lambda row: [
                    row.get('Stage of the process(Coating)', ''),
                    row.get('Critical Parameter(Coating)', ''),
                    row.get('Test(Coating)', ''),
                    row.get('Acceptance Criteria(Coating)', ''),
                    row.get('Actual Results(Coating)', ''),
                    row.get('Remark', '')
                ]
            ), 'IPC-data'),

            # 11) Analytical Results
            (11, "Analytical Results", (
                ['Critical Parameter', 'Acceptance Criteria', 'Actual Results', 'Remark'],
                lambda row: [
                    row.get('Critical Parameters', ''),
                    row.get('Acceptance Criteria', ''),
                    row.get('Actual Results', ''),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 12) Statistical Analysis (IPC Results)
            (12, "Statistical Analysis (IPC Results)", (
                ['No.', 'Test Parameter', 'Min', 'Max', 'Average', 'Remark'],
                lambda idx, row: [
                    str(idx),
                    row.get('Critical Parameters', ''),
                    stat_cells_for_param(stats, row.get('Critical Parameters', ''))[0].get('min', 'N/A'),
                    stat_cells_for_param(stats, row.get('Critical Parameters', ''))[0].get('max', 'N/A'),
                    stat_cells_for_param(stats, row.get('Critical Parameters', ''))[0].get('average', 'N/A'),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 13) Process Capability Analysis (IPC Results)
            (13, "Process Capability Analysis (IPC Results)", (
                ['No.', 'Test Parameter', 'Specification Limit (LSL & USL)', 'Control Limit (LCL & UCL)', 'Cp value', 'CPUvalue', 'CPLvalue', 'Cpk value', 'Acceptance Criteria', 'Remark'],
                lambda idx, row: [
                    str(idx),
                    row.get('Critical Parameters', ''),
                    f"LSL={stats['spec_limits'].get(normalize_param(row.get('Critical Parameters', '')), {}).get('LSL', '')}, "
                    f"USL={stats['spec_limits'].get(normalize_param(row.get('Critical Parameters', '')), {}).get('USL', '')}",
                    row.get('Control Limit (LCL & UCL)', ''),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[2]),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[3]),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[4]),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[5]),
                    row.get('Acceptance Criteria', ''),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 14) Statistical Analysis (Analytical Results)
            (14, "Statistical Analysis (Analytical Results)", (
                ['No.', 'Test Parameter', 'Min', 'Max', 'Average', 'Remark'],
                lambda idx, row: [
                    str(idx),
                    row.get('Critical Parameters', ''),
                    stat_cells_for_param(stats, row.get('Critical Parameters', ''))[0].get('min', 'N/A'),
                    stat_cells_for_param(stats, row.get('Critical Parameters', ''))[0].get('max', 'N/A'),
                    stat_cells_for_param(stats, row.get('Critical Parameters', ''))[0].get('average', 'N/A'),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 15) Process Capability Analysis (Analytical Results)
            (15, "Process Capability Analysis (Analytical Results)", (
                ['No.', 'Test Parameter', 'Specification Limit (LSL & USL)', 'Control Limit (LCL & UCL)', 'Cp value', 'CPUvalue', 'CPLvalue', 'Cpk value', 'Acceptance Criteria', 'Remark'],
                lambda idx, row: [
                    str(idx),
                    row.get('Critical Parameters', ''),
                    f"LSL={stats['spec_limits'].get(normalize_param(row.get('Critical Parameters', '')), {}).get('LSL', '')}, "
                    f"USL={stats['spec_limits'].get(normalize_param(row.get('Critical Parameters', '')), {}).get('USL', '')}",
                    row.get('Control Limit (LCL & UCL)', ''),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[2]),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[3]),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[4]),
                    fmt2(stat_cells_for_param(stats, row.get('Critical Parameters', ''))[5]),
                    row.get('Acceptance Criteria', ''),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 16) Stability Studies
            (16, "Stability Studies", (
                ['Material Name', 'Material No.', 'Batch No.', 'Study Type', 'Time Point', 'Condition'],
                lambda row: [
                    row.get('Material Name', ''),
                    row.get('Material No.', ''),
                    row.get('Batch No.', ''),
                    row.get('Study Type', ''),
                    row.get('Time Point', ''),
                    row.get('Condition', '')
                ]
            ), 'Batches Manufactured'),

            # 17) Statistical Analysis (Stability Results)
            (17, "Statistical Analysis (Stability Results)", (
                ['No.', 'Stability Program', 'Test Parameter', 'Specification Limit (LSL & USL)', 'Control Limit (LCL & UCL)', 'Result of Control Chart', 'Remark'],
                lambda idx, row: [
                    str(idx),
                    row.get('Stability Program', ''),
                    row.get('Critical Parameters', ''),
                    row.get('Specification Limit (LSL & USL)', ''),
                    row.get('Control Limit (LCL & UCL)', ''),
                    row.get('Result of Control Chart', ''),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 18) Process Capability Analysis (Stability Results)
            (18, "Process Capability Analysis (Stability Results)", (
                ['No.', 'Stability Program', 'Test Parameter', 'Specification Limit (LSL & USL)', 'Control Limit (LCL & UCL)', 'Cp value', 'CPUvalue', 'CPLvalue', 'Cpk value', 'Remark'],
                lambda idx, row: [
                    str(idx),
                    row.get('Stability Program', ''),
                    row.get('Test Parameter', ''),
                    row.get('Specification Limit (LSL & USL)', ''),
                    row.get('Control Limit (LCL & UCL)', ''),
                    fmt2(stat_cells_for_param(stats, row.get('Test Parameter', ''))[2]),
                    fmt2(stat_cells_for_param(stats, row.get('Test Parameter', ''))[3]),
                    fmt2(stat_cells_for_param(stats, row.get('Test Parameter', ''))[4]),
                    fmt2(stat_cells_for_param(stats, row.get('Test Parameter', ''))[5]),
                    row.get('Remark', '')
                ]
            ), '5.5'),

            # 19) OOS Overview
            (19, "OOS Overview", (
                ['Material Name', 'Confirmed/Unconfirmed', 'Reference to Deviation No.', 'Root Cause', 'CAPA'],
                lambda row: [
                    row.get('Material Name (Rework)', ''),
                    # row.get('Material No.', ''),
                    # row.get('Number of OOS', 0),
                    row.get('Confirmed/Unconfirmed', ''),
                    row.get('Deviation Reference', ''),
                    row.get('Rework Description', ''),
                    row.get('CAPA', '')
                ]
            ), 'Rework or Reprocessing'),

            # 20) Deviation Overview
            (20, "Deviation Overview", (
                ['No.', 'Material Name', 'Material No.', 'Batch No.', 'Local Batch No.', 'Number of Deviations', 'Critically (Critical/ Non-critical)', 'Defect Type'],
                lambda idx, row: [
                    str(idx),
                    row.get('Material Name', ''),
                    row.get('Material No.', ''),
                    row.get('Batch No.', ''),
                    row.get('Local Batch No', ''),
                    row.get('Number of Deviations', 0),
                    row.get('Critically (Critical/ Non-critical)', ''),
                    row.get('Defect Type', '')
                ]
            ), ' 6.1 Deviations'),

            

            # 21) Critical Deviations
            (21, "Critical Deviations", (
                ['No.', 'Short Description', 'Root Cause', 'CAPA', 'PIC', 'Status of Deviation Report'],
                lambda idx, row: [
                    str(idx),
                    row.get('Description(critical)', ''),
                    row.get('Root Cause', ''),
                    row.get('CAPA(critical deviation)', ''),
                    row.get('PIC', ''),
                    row.get('Status of Deviation Report(critical)', '')
                ]
            ), ' 6.1 Deviations'),

            # 22) Non-Critical Deviations
            (22, "Non-Critical Deviations", (
                ['No.', 'Short Description', 'Root Cause', 'CAPA', 'PIC', 'Status of Deviation Report'],
                lambda idx, row: [
                    str(idx),
                    row.get('Description(Non critical)', ''),
                    row.get('Root Cause(Non Critical)', ''),
                    row.get('CAPA(Non-critical deviation)', ''),
                    row.get('PIC(Non-Critical)', ''),
                    row.get('Status of Deviation Report(Non critical)', '')
                ]
            ), ' 6.1 Deviations'),

            # 23) Process Changes
            (23, "Process Changes", (
                ['Change No.', 'Change Type', 'Short Description', 'Date of Approval', 'Status', 'Remark'],
                lambda row: [
                    row.get('Change No. (Process)', ''),
                    row.get('Change Type (Process)', ''),
                    row.get('Short Description', ''),
                    (pd.to_datetime(row.get('Date of Approval', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Date of Approval', ''), errors='coerce'))
                     else ''),
                    row.get('Status', ''),
                    row.get('Remark', '')
                ]
            ), 'Process Changes'),

            # 24) Analytical Changes
            (24, "Analytical Changes", (
                ['Change No.', 'Change Type', 'Short Description', 'Date of Approval', 'Status', 'Remark'],
                lambda row: [
                    row.get('Change No. (Analytical)', ''),
                    row.get('Change Type (Analytical)', ''),
                    row.get('Short Description', ''),
                    (pd.to_datetime(row.get('Date of Approval', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Date of Approval', ''), errors='coerce'))
                     else ''),
                    row.get('Status', ''),
                    row.get('Remark', '')
                ]
            ), 'Analytical Changes'),

            # 25) Specification Changes
            (25, "Specification Changes", (
                ['Change No.', 'Change Type', 'Short Description', 'Date of Approval', 'Status', 'Remark'],
                lambda row: [
                    row.get('Change No. (Other)', ''),
                    row.get('Change Type (Specification)', ''),
                    row.get('Short Description', ''),
                    (pd.to_datetime(row.get('Date of Approval', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Date of Approval', ''), errors='coerce'))
                     else ''),
                    row.get('Status', ''),
                    row.get('Remark', '')
                ]
            ), 'Specification Changes'),

            # 26) Other Changes
            (26, "Other Changes", (
                ['Change No.', 'Change Type', 'Short Description', 'Date of Approval', 'Status', 'Remark'],
                lambda row: [
                    row.get('Change No. (Other)', ''),
                    row.get('Change Type (Other)', ''),
                    row.get('Short Description', ''),
                    (pd.to_datetime(row.get('Date of Approval', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Date of Approval', ''), errors='coerce'))
                     else ''),
                    row.get('Status', ''),
                    row.get('Remark', '')
                ]
            ), 'Other Changes'),

            # 27) Validation Activities
            (27, "Validation Activities", (
                ['Process Step', 'Validation Document Reference', 'Status'],
                lambda row: [
                    row.get('Process Step', ''),
                    row.get('Validation Document Reference', ''),
                    row.get('Status', '')
                ]
            ), 'Validation Activities'),

            # 28) Qualified Equipment
            (28, "Qualified Equipment", (
                ['Equipment/Utility', 'ID Equipment', 'Date Of Qualification', 'Change/Deviation', 'Next Qualification'],
                lambda row: [
                    row.get('Equipment/Utility', ''),
                    row.get('ID Equipment', ''),
                    (pd.to_datetime(row.get('Date Of Qualification', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Date Of Qualification', ''), errors='coerce'))
                     else ''),
                    row.get('Change/Deviation', ''),
                    (pd.to_datetime(row.get('Next Qualification', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Next Qualification', ''), errors='coerce'))
                     else '')
                ]
            ), 'Qualified Equipment'),

            # 29) Quality Agreements
            (29, "Quality Agreements", (
                ['Name of Contractor/ Sandoz Affiliates', 'Reference', 'Date of review', 'Valid (Yes/ No)', 'Remark'],
                lambda row: [
                    row.get('Name of Contractor/ Sandoz Affiliates', ''),
                    row.get('Quality Agreement', ''),
                    (pd.to_datetime(row.get('Date of review', ''), errors='coerce').strftime('%Y-%m-%d')
                     if pd.notna(pd.to_datetime(row.get('Date of review', ''), errors='coerce'))
                     else ''),
                    row.get('Valid (Yes/ No)', ''),
                    row.get('Remark', '')
                ]
            ), 'Quality Agreement'),

            # 30) Key Regulatory Attributes
            (30, "Key Regulatory Attributes", (
                ['Manufacturing Site Name', 'Location', 'Packaging Site', 'Location', 'Shelf Life', 'Description of Manufacturing Process', 'Analytical Test Site', 'Location', 'Description of Process Controls'],
                lambda row: [
                    row.get('Manufacturing Site Name', ''),
                    row.get('Manufacturing Site Location', ''),
                    row.get('Packaging Site', ''),
                    row.get('Packaging Site Location', ''),
                    row.get('Shelf Life', ''),
                    row.get('Stage of the Process', ''),
                    row.get('Analytical Test Site', ''),
                    row.get('Analytical Test Site Location', ''),
                    row.get('Critical Parameter', '')
                ]
            ), None),

            # 31) Technical Complaints
            (31, "Technical Complaints", (
                ['Complaint No.', 'Material Name', 'Material No.', 'Batch No.', 'Short Description', 'Root Cause', 'CAPA', 'Conclusion'],
                lambda row: [
                    row.get('Complaint No.', ''),
                    row.get('Material Name', ''),
                    row.get('Material No.(complaients)', ''),
                    row.get('Batch No. (complaients)', ''),
                    row.get('Short Description', ''),
                    row.get('Root Cause', ''),
                    row.get('CAPA', ''),
                    row.get('Conclusion', '')
                ]
            ), 'Technical Complaints'),

            # 32) Medical Complaints
            (32, "Medical Complaints", (
                ['Complaint No.', 'Material Name', 'Material No.', 'Batch No.', 'Short Description', 'Root Cause', 'CAPA', 'Conclusion'],
                lambda row: [
                    row.get('Complaint No.', ''),
                    row.get('Material Name', ''),
                    row.get('Material No.', ''),
                    row.get('Batch No.', ''),
                    row.get('Short Description', ''),
                    row.get('Root Cause', ''),
                    row.get('CAPA', ''),
                    row.get('Conclusion', '')
                ]
            ), None),

            # 33) Returned Products
            (33, "Returned Products", (
                ['Batch No.', 'Total Number of Returned', 'Reason'],
                lambda row: [
                    row.get('Batch No.', ''),
                    row.get('Total Number of Returned', 0),
                    row.get('Reason', '')
                ]
            ), None),

            # 34) Recalls
            (34, "Recalls", (
                ['Batch No.', 'Total Number of Recalls', 'Reason'],
                lambda row: [
                    row.get('Batch No.', ''),
                    row.get('Total Number of Recalls', 0),
                    row.get('Reason', '')
                ]
            ), None),

            # 35) CAPA Plan
            (35, "CAPA Plan", (
                ['Action Descriptions', 'PIC', 'Due Date'],
                lambda row: [
                    row.get('Action Descriptions', ''),
                    row.get('PIC', ''),
                    row.get('Due Date', ''),
                ]
            ), ' 6.1 Deviations'),
        ]

        # Fill dynamic tables
        for table_index, section_name, (headers, data_func), sheet_name in table_sections:
            if len(doc.tables) <= table_index:
                logger.warning(f"Table {table_index} for '{section_name}' not found in template.")
                doc.add_paragraph(f"Section '{section_name}' could not be populated due to missing table.")
                continue

            table = doc.tables[table_index]
            data_list = []

            if sheet_name and sheet_name in quality_data:
                df = quality_data[sheet_name]
                if section_name == "Batches Manufactured":
                    if not df.empty:
                        data_list.append(data_func(df))
                else:
                    for idx, row in df.iterrows():
                        if 'No.' in headers:
                            data_list.append(data_func(idx + 1, row))
                        else:
                            data_list.append(data_func(row))

            max_records = table_record_limits.get(table_index, len(data_list))
            data_list = data_list[:max_records]

            if data_list:
                fill_table_safely(table, 1, data_list, headers=headers)
                set_table_header_bg_color(table.rows[0], "D3D3D3")
            else:
                logger.info(f"No data available for {section_name} (Sheet '{sheet_name}' not found).")

        # Clean temp images
        for path in [chart_path, assay_chart_path]:
            if os.path.exists(path):
                try: os.remove(path)
                except Exception as e: logger.warning(f"Error removing chart file {path}: {str(e)}")
        try: os.unlink(tmp_path)
        except Exception as e: logger.warning(f"Error removing temporary file {tmp_path}: {str(e)}")

        return doc
    except Exception as e:
        logger.error(f"Error generating report: {str(e)}")
        st.error(f"Error generating report: {str(e)}")
        return None

# Streamlit App
def main():
    st.title("Product Quality Review (PQR) Generator")

    data_file = st.file_uploader("Upload Data File (Excel)", type=["xlsx", "xls"])
    template_file = st.file_uploader("Upload PQR Template (DOCX)", type=["docx"])

    if not data_file or not template_file:
        st.warning("Please upload both an Excel data file and a DOCX template.")
        return

    sheets, error = load_data(data_file)
    if error:
        st.error(error)
        return

    st.sidebar.header("Approval Information")
    prepared_by = st.sidebar.text_input("Prepared By", "")
    reviewed_by = st.sidebar.text_input("Reviewed By", "")
    approved_by = st.sidebar.text_input("Approved By", "")

    filter_by_material = st.checkbox("Filter by Material Number")
    material_no = None
    if filter_by_material:
        material_options = sheets['Batches Manufactured']['Material No.'].unique().tolist()
        if not material_options:
            st.warning("No material numbers found in the data.")
            return
        material_no = st.selectbox(
            "Select Material Number",
            options=material_options,
            format_func=lambda x: f"{x} - {sheets['Batches Manufactured'][sheets['Batches Manufactured']['Material No.'] == x]['Material Name'].iloc[0] if not sheets['Batches Manufactured'][sheets['Batches Manufactured']['Material No.'] == x].empty else 'Unknown'}"
        )

    if st.button("Generate PQR Report"):
        with st.spinner("Generating report..."):
            with display_logs():
                template_bytes = template_file.read()
                doc = generate_pqr_report(template_bytes, sheets, prepared_by, reviewed_by, approved_by, material_no)
                if doc:
                    doc_stream = io.BytesIO()
                    doc.save(doc_stream)
                    doc_stream.seek(0)
                    file_name = f"PQR_{material_no if material_no else 'ALL'}_{datetime.now().year}.docx"
                    st.download_button(
                        label="Download PQR Report",
                        data=doc_stream,
                        file_name=file_name,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                    st.success("Report generated successfully!")

if __name__ == "__main__":
    main()
from flask import Flask, request, jsonify, send_file, render_template
import pandas as pd
import io
import os
import uuid
import copy
from werkzeug.utils import secure_filename
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.styles.differential import DifferentialStyle
import re

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
OUTPUT_FOLDER = os.path.join(os.path.dirname(__file__), 'outputs')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'xlsm', 'xlsb', 'csv', 'tsv', 'ods'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def get_ext(filename):
    return filename.rsplit('.', 1)[1].lower() if '.' in filename else ''

def read_file_meta(filepath, filename):
    """Read headers and row count only (for step 1 analysis). Uses pandas for all types."""
    ext = get_ext(filename)
    try:
        if ext == 'csv':
            df = pd.read_csv(filepath, dtype=str, nrows=None)
        elif ext == 'tsv':
            df = pd.read_csv(filepath, sep='\t', dtype=str)
        elif ext in ('xlsx', 'xlsm'):
            df = pd.read_excel(filepath, dtype=str, engine='openpyxl')
        elif ext == 'xls':
            df = pd.read_excel(filepath, dtype=str, engine='xlrd')
        elif ext == 'xlsb':
            df = pd.read_excel(filepath, dtype=str, engine='pyxlsb')
        elif ext == 'ods':
            df = pd.read_excel(filepath, dtype=str, engine='odf')
        else:
            df = pd.read_excel(filepath, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        return list(df.columns), len(df), None
    except Exception as e:
        return None, None, str(e)


def adjust_formula(formula, row_offset, col_map):
    """
    Adjust a formula when copying to a new row.
    row_offset: integer, how many rows down from original position
    col_map: dict mapping old_col_letter -> new_col_letter (for renamed columns)
    """
    if not formula or not isinstance(formula, str) or not formula.startswith('='):
        return formula

    def shift_ref(match):
        prefix = match.group(1)   # optional sheet ref like Sheet1!
        col    = match.group(2)   # column letters
        abs_c  = match.group(3)   # $ before col
        abs_r  = match.group(4)   # $ before row
        row    = match.group(5)   # row number

        new_col = col_map.get(col.upper(), col)
        if abs_r:
            new_row = row
        else:
            new_row = str(int(row) + row_offset)
        return f"{prefix}{abs_c}{new_col}{abs_r}{new_row}"

    pattern = re.compile(
        r"((?:[A-Za-z0-9_]+!)?)(\$?)([A-Za-z]+)(\$?)(\d+)"
    )
    return pattern.sub(shift_ref, formula)


def copy_cell(src_cell, dst_cell, row_offset=0, col_map=None):
    """Copy value/formula + all formatting from src to dst."""
    if col_map is None:
        col_map = {}

    # Value or formula
    if src_cell.data_type == 'f' or (isinstance(src_cell.value, str) and src_cell.value.startswith('=')):
        dst_cell.value = adjust_formula(src_cell.value, row_offset, col_map)
    else:
        dst_cell.value = src_cell.value

    # Font
    if src_cell.font:
        dst_cell.font = copy.copy(src_cell.font)

    # Fill
    if src_cell.fill:
        dst_cell.fill = copy.copy(src_cell.fill)

    # Border
    if src_cell.border:
        dst_cell.border = copy.copy(src_cell.border)

    # Alignment
    if src_cell.alignment:
        dst_cell.alignment = copy.copy(src_cell.alignment)

    # Number format
    if src_cell.number_format:
        dst_cell.number_format = src_cell.number_format


def consolidate_excel_files(files_info, header_mapping, final_columns,
                             add_source_column, source_column_name, output_filename):
    """
    Core consolidation engine.
    Preserves cell formatting and formulas from source files.
    Returns bytes of the output xlsx.
    """
    from openpyxl import Workbook
    from openpyxl.utils import get_column_letter

    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = "Consolidated"

    # Build final column list with source column prepended if needed
    if add_source_column:
        all_final = [source_column_name] + [c for c in final_columns if c != source_column_name]
    else:
        all_final = list(final_columns)

    # Write header row (plain styled)
    for ci, col_name in enumerate(all_final, 1):
        cell = out_ws.cell(row=1, column=ci, value=col_name)
        cell.font = Font(bold=True, color='FFFFFF', name='Calibri', size=11)
        cell.fill = PatternFill('solid', start_color='1E3A5F')
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # Track current output row (data starts at row 2)
    current_out_row = 2

    for fi in files_info:
        ext = get_ext(fi['saved_name'])
        fpath = fi['path']

        # Build reverse map: original_col_name -> final_col_name
        orig_to_final = {}
        for final_name, orig_names in header_mapping.items():
            if final_name not in final_columns:
                continue
            for on in orig_names:
                orig_to_final[on] = final_name

        if ext in ('xlsx', 'xlsm'):
            # ── openpyxl path: preserves formatting & formulas ──────────────
            src_wb = load_workbook(fpath, data_only=False)
            src_ws = src_wb.active

            # Map header name -> column index in source
            src_header_row = [src_ws.cell(1, c).value for c in range(1, src_ws.max_column + 1)]
            src_col_idx = {}   # original_col_name -> 1-based col index in source
            for ci, hdr in enumerate(src_header_row, 1):
                if hdr is not None:
                    src_col_idx[str(hdr).strip()] = ci

            # Map final_col_name -> source col index
            final_to_src_ci = {}
            for orig_name, src_ci in src_col_idx.items():
                fn = orig_to_final.get(orig_name, orig_name)
                if fn in all_final:
                    final_to_src_ci[fn] = src_ci

            # Build letter map for formula adjustment: src col letter -> dst col letter
            col_letter_map = {}
            for fn, src_ci in final_to_src_ci.items():
                dst_ci = all_final.index(fn) + 1
                col_letter_map[get_column_letter(src_ci).upper()] = get_column_letter(dst_ci).upper()

            # Copy data rows
            for src_row_idx in range(2, src_ws.max_row + 1):
                row_offset = (current_out_row - src_row_idx)

                for fn in all_final:
                    dst_ci = all_final.index(fn) + 1
                    dst_cell = out_ws.cell(row=current_out_row, column=dst_ci)

                    if fn == source_column_name and add_source_column:
                        dst_cell.value = fi['original_name']
                        continue

                    src_ci = final_to_src_ci.get(fn)
                    if src_ci is None:
                        dst_cell.value = None
                        continue

                    src_cell = src_ws.cell(row=src_row_idx, column=src_ci)
                    copy_cell(src_cell, dst_cell, row_offset=row_offset, col_map=col_letter_map)

                # Copy row height
                if src_row_idx in src_ws.row_dimensions:
                    rd = src_ws.row_dimensions[src_row_idx]
                    if rd.height:
                        out_ws.row_dimensions[current_out_row].height = rd.height

                current_out_row += 1

            # Copy column widths from first file that defines them
            for fn in all_final:
                src_ci = final_to_src_ci.get(fn)
                if src_ci:
                    src_letter = get_column_letter(src_ci)
                    dst_ci = all_final.index(fn) + 1
                    dst_letter = get_column_letter(dst_ci)
                    if src_letter in src_ws.column_dimensions:
                        w = src_ws.column_dimensions[src_letter].width
                        if w and dst_letter not in out_ws.column_dimensions:
                            out_ws.column_dimensions[dst_letter].width = w

        else:
            # ── pandas path: csv / xls / xlsb / ods ───────────────────────
            try:
                if ext == 'csv':
                    df = pd.read_csv(fpath, dtype=str)
                elif ext == 'tsv':
                    df = pd.read_csv(fpath, sep='\t', dtype=str)
                elif ext == 'xls':
                    df = pd.read_excel(fpath, dtype=str, engine='xlrd')
                elif ext == 'xlsb':
                    df = pd.read_excel(fpath, dtype=str, engine='pyxlsb')
                elif ext == 'ods':
                    df = pd.read_excel(fpath, dtype=str, engine='odf')
                else:
                    df = pd.read_excel(fpath, dtype=str)
            except Exception as e:
                raise RuntimeError(f"Cannot read {fi['original_name']}: {e}")

            df.columns = [str(c).strip() for c in df.columns]

            # Rename source cols -> final names
            rename_map = {}
            for orig_name in df.columns:
                fn = orig_to_final.get(orig_name, orig_name)
                if fn != orig_name:
                    rename_map[orig_name] = fn
            if rename_map:
                df = df.rename(columns=rename_map)

            for _, row in df.iterrows():
                for fn in all_final:
                    dst_ci = all_final.index(fn) + 1
                    dst_cell = out_ws.cell(row=current_out_row, column=dst_ci)
                    if fn == source_column_name and add_source_column:
                        dst_cell.value = fi['original_name']
                    elif fn in row.index:
                        val = row[fn]
                        dst_cell.value = None if pd.isna(val) else val
                    else:
                        dst_cell.value = None
                current_out_row += 1

    # Auto-width for any columns not yet sized
    for ci, fn in enumerate(all_final, 1):
        letter = get_column_letter(ci)
        if letter not in out_ws.column_dimensions or not out_ws.column_dimensions[letter].width:
            max_len = max(
                (len(str(out_ws.cell(r, ci).value or '')) for r in range(1, min(current_out_row, 200))),
                default=10
            )
            out_ws.column_dimensions[letter].width = min(max_len + 4, 55)

    out_ws.freeze_panes = 'A2'

    buf = io.BytesIO()
    out_wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ──────────────────────────────────────────────────────────────────────
# ROUTES
# ──────────────────────────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload_files():
    if 'files' not in request.files:
        return jsonify({'error': 'No files provided'}), 400
    files = request.files.getlist('files')
    session_id = str(uuid.uuid4())
    session_dir = os.path.join(UPLOAD_FOLDER, session_id)
    os.makedirs(session_dir, exist_ok=True)
    uploaded = []
    for f in files:
        if not f or not allowed_file(f.filename):
            continue
        fname = secure_filename(f.filename)
        fpath = os.path.join(session_dir, fname)
        base, ext_ = os.path.splitext(fname)
        counter = 1
        while os.path.exists(fpath):
            fname = f"{base}_{counter}{ext_}"
            fpath = os.path.join(session_dir, fname)
            counter += 1
        f.save(fpath)
        headers, row_count, err = read_file_meta(fpath, fname)
        if err:
            return jsonify({'error': f'Could not read {f.filename}: {err}'}), 400
        uploaded.append({
            'id': str(uuid.uuid4()),
            'original_name': f.filename,
            'saved_name': fname,
            'path': fpath,
            'headers': headers,
            'row_count': row_count,
            'session_id': session_id
        })
    if not uploaded:
        return jsonify({'error': 'No valid files uploaded'}), 400
    return jsonify({'session_id': session_id, 'files': uploaded})


@app.route('/analyze', methods=['POST'])
def analyze_headers():
    data = request.json
    files_info = data.get('files', [])
    if not files_info:
        return jsonify({'error': 'No files provided'}), 400

    all_header_sets = [set(fi['headers']) for fi in files_info]
    first = all_header_sets[0]
    all_same = all(h == first for h in all_header_sets[1:]) if len(all_header_sets) > 1 else True
    same_order = all(fi['headers'] == files_info[0]['headers'] for fi in files_info[1:]) if len(files_info) > 1 else True

    union_headers = []
    seen = set()
    for fi in files_info:
        for h in fi['headers']:
            if h not in seen:
                union_headers.append(h)
                seen.add(h)

    if all_same and same_order:
        status = 'identical'
    elif all_same:
        status = 'same_headers_diff_order'
    else:
        status = 'different'

    return jsonify({
        'status': status,
        'union_headers': union_headers,
        'file_header_map': [{'file_id': fi['id'], 'file_name': fi['original_name'], 'headers': fi['headers']} for fi in files_info],
        'all_same': all_same
    })


@app.route('/consolidate', methods=['POST'])
def consolidate():
    data = request.json
    files_info   = data.get('files', [])
    header_mapping    = data.get('header_mapping', {})
    final_columns     = data.get('final_columns', [])
    add_source_column = data.get('add_source_column', True)
    source_column_name= data.get('source_column_name', 'Source File')
    output_filename   = data.get('output_filename', 'consolidated')

    if not files_info:
        return jsonify({'error': 'No files'}), 400

    # Derive final_columns from mapping if not provided
    if not final_columns:
        seen = set()
        for fi in files_info:
            for h in fi['headers']:
                fn = next((k for k, v in header_mapping.items() if h in v), h)
                if fn not in seen:
                    final_columns.append(fn)
                    seen.add(fn)

    try:
        xlsx_bytes = consolidate_excel_files(
            files_info, header_mapping, final_columns,
            add_source_column, source_column_name, output_filename
        )
    except Exception as e:
        import traceback; traceback.print_exc()
        return jsonify({'error': str(e)}), 500

    # Store in memory-keyed temp file for download
    out_id = str(uuid.uuid4())[:12]
    safe_name = ''.join(c for c in output_filename if c.isalnum() or c in ('_', '-')) or 'consolidated'
    out_path = os.path.join(OUTPUT_FOLDER, f'{out_id}.xlsx')
    with open(out_path, 'wb') as fh:
        fh.write(xlsx_bytes)

    # Count rows (subtract header)
    from openpyxl import load_workbook as lw
    wb_check = lw(out_path, read_only=True)
    ws_check = wb_check.active
    rows = ws_check.max_row - 1
    cols = ws_check.max_column
    wb_check.close()

    return jsonify({
        'success': True,
        'output_file': out_id,
        'output_filename': safe_name,
        'rows': rows,
        'columns': cols
    })


@app.route('/download/<file_id>')
def download(file_id):
    safe_id = ''.join(c for c in file_id if c.isalnum() or c == '-')
    fname = request.args.get('name', 'consolidated')
    safe_fname = ''.join(c for c in fname if c.isalnum() or c in ('_', '-')) or 'consolidated'
    path = os.path.join(OUTPUT_FOLDER, f'{safe_id}.xlsx')
    if not os.path.exists(path):
        return 'File not found', 404
    return send_file(path, as_attachment=True, download_name=f'{safe_fname}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


if __name__ == '__main__':
    import os
    port = int(os.environ.get('FLASK_PORT', 5000))
    debug = os.environ.get('FLASK_ENV', 'production') != 'production'
    app.run(host='127.0.0.1', port=port, debug=debug, use_reloader=False)

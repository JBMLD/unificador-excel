import os
import io
import pandas as pd
from flask import Flask, render_template, request, send_file, jsonify

app = Flask(__name__)

# Configuration
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB max upload size

def normalize_string(s):
    if pd.isna(s):
        return ""
    return str(s).strip().upper()

def find_header_row(file_stream):
    try:
        # Read the first 20 rows to find the header
        # We need to reset the stream pointer after reading
        file_stream.seek(0)
        df_temp = pd.read_excel(file_stream, header=None, nrows=20)
        file_stream.seek(0)
        
        target_cols = {"NOMBRE", "RFC", "NSS", "CURP"}
        
        for i, row in df_temp.iterrows():
            row_vals = {normalize_string(val) for val in row.values}
            if target_cols.issubset(row_vals):
                return i
        
        # Looser check
        for i, row in df_temp.iterrows():
            row_vals = {normalize_string(val) for val in row.values}
            if len(target_cols.intersection(row_vals)) >= 3:
                return i
                
    except Exception as e:
        print(f"Error reading header: {e}")
    
    return None

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_files():
    if 'files[]' not in request.files:
        return jsonify({'error': 'No se encontraron archivos en la petición.'}), 400
        
    files = request.files.getlist('files[]')
    if not files or files[0].filename == '':
        return jsonify({'error': 'No seleccionaste ningún archivo.'}), 400

    all_data = []
    processed_count = 0

    for file in files:
        if file and file.filename.endswith('.xlsx'):
            header_idx = find_header_row(file)
            
            if header_idx is not None:
                # We already reset the stream in find_header_row
                df = pd.read_excel(file, header=header_idx)
                
                # Normalize column names
                df.columns = [normalize_string(col) for col in df.columns]
                
                cols_to_keep = []
                for target in ["NOMBRE", "RFC", "NSS", "CURP"]:
                    if target in df.columns:
                        cols_to_keep.append(target)
                    else:
                        matched = False
                        for col in df.columns:
                            if target in col:
                                cols_to_keep.append(col)
                                matched = True
                                break
                
                if cols_to_keep:
                    extracted_df = df[cols_to_keep].copy()
                    
                    # Rename columns to standard
                    rename_dict = {}
                    for col in extracted_df.columns:
                        for target in ["NOMBRE", "RFC", "NSS", "CURP"]:
                            if target in col:
                                rename_dict[col] = target
                                break
                                
                    extracted_df = extracted_df.rename(columns=rename_dict)
                    extracted_df['Archivo_Origen'] = file.filename
                    
                    # Drop entirely empty rows based on our target cols
                    extracted_df.dropna(subset=["NOMBRE", "RFC", "NSS", "CURP"], how='all', inplace=True)
                    
                    all_data.append(extracted_df)
                    processed_count += 1
            else:
                print(f"Advertencia: No se encontraron los encabezados esperados en {file.filename}")

    if not all_data:
        return jsonify({'error': 'No se encontraron datos válidos en los archivos proporcionados.'}), 400

    # Concatenate all DataFrames
    final_df = pd.concat(all_data, ignore_index=True)
    
    # Reorder
    expected_order = ["NOMBRE", "RFC", "NSS", "CURP", "Archivo_Origen"]
    existing_cols = [c for c in expected_order if c in final_df.columns]
    final_df = final_df[existing_cols]
    
    # Save to BytesIO buffer
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        final_df.to_excel(writer, index=False, sheet_name='Trabajadores')
    
    output.seek(0)
    
    return send_file(
        output,
        download_name="Reporte_Trabajadores_Unificado.xlsx",
        as_attachment=True,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

if __name__ == '__main__':
    # Usado para pruebas locales
    app.run(debug=True, host='0.0.0.0', port=5000)

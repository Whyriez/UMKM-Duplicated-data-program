from flask import Flask, render_template, request, send_file
import pandas as pd
from openpyxl import load_workbook
import io
import re
from difflib import SequenceMatcher

app = Flask(__name__)

# --- KONFIGURASI ---
HEADER_ROW_PANDAS = 1
DATA_START_ROW_EXCEL = 4
COL_INDEX_IDSBR = 1
COL_INDEX_STATUS = 13
COL_INDEX_MASTER_ID = 14

# THRESHOLD TINGGI (98%)
THRESHOLD = 0.98

# KAMUS SINGKATAN (Wajib ada biar 98% tetap akurat meski ada singkatan)
KAMUS_TYPO = {
    'JL': 'JALAN', 'JLN': 'JALAN', 'DSN': 'DUSUN', 'KP': 'KAMPUNG',
    'KEC': 'KECAMATAN', 'KAB': 'KABUPATEN', 'NO': 'NOMOR',
    'RT': '', 'RW': '', 'BLK': 'BLOK',
    'KOMPLEK': 'KOMPLEKS', 'WARUNG': 'TOKO', 'WR': 'TOKO',
    'UD': '', 'CV': '', 'PT': '', 'TB': 'TOKO'
}


@app.route('/', methods=['GET', 'POST'])
def upload_file():
    if request.method == 'POST':
        if 'file' not in request.files:
            return 'Tidak ada file', 400

        file = request.files['file']
        if file.filename == '':
            return 'Nama file kosong', 400

        if file:
            try:
                # 1. BACA DATA
                df = pd.read_excel(file, header=HEADER_ROW_PANDAS)

                # --- 2. PEMBERSIHAN DATA (NORMALISASI) ---
                def clean_text(text):
                    if pd.isna(text): return ""
                    text = str(text).upper()
                    # Hapus simbol
                    text = re.sub(r'[^\w\s]', ' ', text)

                    # Ganti singkatan pakai Kamus
                    words = text.split()
                    fixed_words = [KAMUS_TYPO.get(w, w) for w in words]
                    text = " ".join(fixed_words)

                    # Hapus spasi ganda
                    text = re.sub(r'\s+', ' ', text).strip()
                    return text

                df['nama_clean'] = df['nama_usaha'].apply(clean_text)
                df['alamat_clean'] = df['alamat'].apply(clean_text)

                # Kita tetap butuh kunci gabungan CUMA untuk keperluan SORTING
                # Supaya data yang mirip-mirip posisinya berdekatan
                df['sort_key'] = df['nama_clean'] + " " + df['alamat_clean']

                # --- 3. LOGIKA STRICT 98% (NAMA & ALAMAT TERPISAH) ---

                # Sortir biar yang mirip tetanggaan
                df = df.sort_values(by=['sort_key', 'idsbr'])

                df['group_id'] = -1
                records = df.to_dict('records')

                current_group = 0

                # Variabel penampung data baris sebelumnya
                prev_nama = ""
                prev_alamat = ""

                grouped_records = []

                for i, row in enumerate(records):
                    curr_nama = row['nama_clean']
                    curr_alamat = row['alamat_clean']

                    if i == 0:
                        row['group_id'] = current_group
                        prev_nama = curr_nama
                        prev_alamat = curr_alamat
                    else:
                        # LOGIKA BARU: HITUNG TERPISAH

                        # 1. Hitung Kemiripan Nama
                        if prev_nama == "" or curr_nama == "":
                            ratio_nama = 0
                        elif prev_nama == curr_nama:
                            ratio_nama = 1.0
                        else:
                            ratio_nama = SequenceMatcher(None, prev_nama, curr_nama).ratio()

                        # 2. Hitung Kemiripan Alamat
                        if prev_alamat == "" or curr_alamat == "":
                            ratio_alamat = 0
                        elif prev_alamat == curr_alamat:
                            ratio_alamat = 1.0
                        else:
                            ratio_alamat = SequenceMatcher(None, prev_alamat, curr_alamat).ratio()

                        # SYARAT DUPLIKAT: NAMA > 98% DAN ALAMAT > 98%
                        # Ini mencegah "Nama Beda, Alamat Sama" dianggap duplikat
                        if ratio_nama >= THRESHOLD and ratio_alamat >= THRESHOLD:
                            row['group_id'] = current_group
                            # Jangan update prev_nama/alamat agar tetap bandingkan dengan induk grup
                        else:
                            # Bikin grup baru
                            current_group += 1
                            row['group_id'] = current_group
                            prev_nama = curr_nama
                            prev_alamat = curr_alamat

                    grouped_records.append(row)

                # --- 4. TENTUKAN MASTER & DUPLIKAT ---
                df_processed = pd.DataFrame(grouped_records)

                # Cari ID terkecil di grup
                df_processed['master_id_final'] = df_processed.groupby('group_id')['idsbr'].transform('min')

                def get_final_status(row):
                    if not row['nama_clean']: return None, None  # Skip data kosong

                    if row['idsbr'] == row['master_id_final']:
                        return 1, None  # Master
                    else:
                        return 9, row['master_id_final']  # Duplikat

                results = df_processed.apply(get_final_status, axis=1, result_type='expand')
                df_processed['final_status'] = results[0]
                df_processed['final_master_id'] = results[1]

                # --- 5. TULIS KE EXCEL ---
                data_map = {}
                for _, row in df_processed.iterrows():
                    str_id = str(row['idsbr']).strip()
                    data_map[str_id] = {'status': row['final_status'], 'master': row['final_master_id']}

                file.seek(0)
                book = load_workbook(file)
                sheet = book.active

                for row in sheet.iter_rows(min_row=DATA_START_ROW_EXCEL, max_col=COL_INDEX_MASTER_ID):
                    cell_id = row[COL_INDEX_IDSBR - 1]
                    val_id = str(cell_id.value).strip() if cell_id.value is not None else ""

                    if val_id in data_map:
                        vals = data_map[val_id]
                        if vals['status'] is not None:
                            row[COL_INDEX_STATUS - 1].value = vals['status']
                            val_master = vals['master']
                            if pd.isna(val_master): val_master = None
                            row[COL_INDEX_MASTER_ID - 1].value = val_master

                output = io.BytesIO()
                book.save(output)
                output.seek(0)
                return send_file(output, as_attachment=True, download_name='hasil_cek_duplikasi_strict_98.xlsx',
                                 mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

            except Exception as e:
                return f"<h1>Error :(</h1><p>{str(e)}</p>", 500

    return render_template('index.html')


if __name__ == '__main__':
    app.run(debug=True)
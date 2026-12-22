"""Fungsi bantuan untuk membaca, menyimpan, dan memberi format file Excel."""

from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# File Excel disimpan satu folder dengan program Python.
FILE_EXCEL = Path(__file__).resolve().parent / "peminjaman_buku.xlsx"
NAMA_KOLOM = [
    "No", "Kode Buku", "Judul Buku", "Peminjam",
    "Lama Pinjam", "Total Biaya", "Status"
]
TARIF_PER_HARI = 2000


def buat_header(sheet):
    """Membuat header dan mengatur tampilan awal worksheet."""
    sheet.append(NAMA_KOLOM)

    garis_header = Side(style="thin", color="000000")
    border_header = Border(
        left=garis_header, right=garis_header,
        top=garis_header, bottom=garis_header
    )
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="0000FF")
        cell.fill = PatternFill(fill_type="solid", fgColor="FFFF00")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border_header

    sheet.row_dimensions[1].height = 25
    sheet.freeze_panes = "A2"

    # Lebar kolom dibuat agar isi tabel mudah dibaca.
    lebar_kolom = {
        "A": 5, "B": 15, "C": 30, "D": 22,
        "E": 15, "F": 18, "G": 16
    }
    for kolom, lebar in lebar_kolom.items():
        sheet.column_dimensions[kolom].width = lebar


def buat_file_kosong():
    """Membuat file Excel beserta header jika file belum tersedia."""
    if not FILE_EXCEL.exists():
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Data Peminjaman"
        buat_header(sheet)
        workbook.save(FILE_EXCEL)


def baca_data_excel():
    """Membaca data peminjaman dari file Excel, jika file sudah ada."""
    if not FILE_EXCEL.exists():
        return []

    workbook = load_workbook(FILE_EXCEL, data_only=True)
    sheet = workbook.active
    daftar_data = []

    # Baris data dikenali dari kolom No yang berisi angka.
    for baris in sheet.iter_rows(min_row=2, values_only=True):
        nomor = baris[0] if len(baris) > 0 else None
        kode_buku = baris[1] if len(baris) > 1 else None

        if isinstance(nomor, int) and kode_buku:
            lama_pinjam = int(baris[4])
            total_biaya = lama_pinjam * TARIF_PER_HARI
            status = "TERLAMBAT" if lama_pinjam > 7 else "TEPAT WAKTU"

            daftar_data.append({
                "No": nomor,
                "Kode Buku": str(kode_buku),
                "Judul Buku": str(baris[2]),
                "Peminjam": str(baris[3]),
                "Lama Pinjam": lama_pinjam,
                "Total Biaya": total_biaya,
                "Status": status
            })

    workbook.close()
    return daftar_data


def simpan_data_excel(daftar_data):
    """Menyimpan ulang data dan ringkasan dengan nomor yang berurutan."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Data Peminjaman"
    buat_header(sheet)

    garis_tipis = Side(style="thin", color="000000")
    border_tipis = Border(
        left=garis_tipis, right=garis_tipis,
        top=garis_tipis, bottom=garis_tipis
    )

    total_semua_biaya = 0
    total_semua_hari = 0
    jumlah_terlambat = 0

    for nomor, data in enumerate(daftar_data, start=1):
        lama_pinjam = int(data["Lama Pinjam"])
        total_biaya = lama_pinjam * TARIF_PER_HARI
        status = "TERLAMBAT" if lama_pinjam > 7 else "TEPAT WAKTU"

        nilai_baris = [
            nomor,
            data["Kode Buku"],
            data["Judul Buku"],
            data["Peminjam"],
            lama_pinjam,
            total_biaya,
            status
        ]
        sheet.append(nilai_baris)
        nomor_baris = sheet.max_row

        for cell in sheet[nomor_baris]:
            cell.border = border_tipis
            cell.alignment = Alignment(vertical="center")

        sheet.cell(row=nomor_baris, column=1).alignment = Alignment(horizontal="center")
        sheet.cell(row=nomor_baris, column=5).alignment = Alignment(horizontal="center")
        sheet.cell(row=nomor_baris, column=6).number_format = '"Rp"#,##0'
        sheet.cell(row=nomor_baris, column=7).alignment = Alignment(horizontal="center")

        total_semua_biaya += total_biaya
        total_semua_hari += lama_pinjam
        if status == "TERLAMBAT":
            jumlah_terlambat += 1

    # Satu baris kosong diberikan sebelum bagian ringkasan.
    baris_ringkasan = sheet.max_row + 2
    if daftar_data:
        rata_rata_hari = total_semua_hari / len(daftar_data)
    else:
        rata_rata_hari = 0

    ringkasan = [
        ("Total Biaya Peminjaman", total_semua_biaya, '"Rp"#,##0'),
        ("Rata-rata Lama Pinjam", rata_rata_hari, "0.00"),
        ("Jumlah Peminjaman Terlambat", jumlah_terlambat, "0")
    ]

    for indeks, (label, nilai, format_angka) in enumerate(ringkasan):
        nomor_baris = baris_ringkasan + indeks
        sheet.merge_cells(
            start_row=nomor_baris, start_column=1,
            end_row=nomor_baris, end_column=6
        )
        sel_label = sheet.cell(row=nomor_baris, column=1, value=label)
        sel_label.font = Font(bold=True)
        sel_label.alignment = Alignment(horizontal="left")
        sel_nilai = sheet.cell(row=nomor_baris, column=7, value=nilai)
        sel_nilai.font = Font(bold=True)
        sel_nilai.alignment = Alignment(horizontal="right")
        sel_nilai.number_format = format_angka

        # Border diberikan pada seluruh area ringkasan.
        for kolom in range(1, 8):
            sheet.cell(row=nomor_baris, column=kolom).border = border_tipis

    workbook.save(FILE_EXCEL)
    workbook.close()    
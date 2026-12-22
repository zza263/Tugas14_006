"""Berisi fungsi utama untuk mengelola peminjaman buku (CRUD)."""

from excel_helper import (
    FILE_EXCEL,
    baca_data_excel,
    buat_file_kosong,
    simpan_data_excel,
    TARIF_PER_HARI
)


def input_teks_wajib(prompt):
    """Meminta teks dan mengulang jika pengguna belum mengisi."""
    while True:
        teks = input(prompt).strip()
        if teks:
            return teks
        print("Input tidak boleh kosong. Silakan isi kembali.")


def input_lama_pinjam():
    """Memastikan lama pinjam berupa bilangan bulat positif."""
    while True:
        try:
            lama_pinjam = int(input("Lama pinjam (hari): "))
            if lama_pinjam < 1:
                print("Lama pinjam minimal 1 hari.")
                continue
            return lama_pinjam
        except ValueError:
            print("Error: lama pinjam harus berupa bilangan bulat.")


def buat_data_baru(kode_buku, judul_buku, peminjam, lama_pinjam):
    """Membuat satu data dan menghitung biaya serta status otomatis."""
    total_biaya = lama_pinjam * TARIF_PER_HARI
    status = "TERLAMBAT" if lama_pinjam > 7 else "TEPAT WAKTU"

    return {
        "Kode Buku": kode_buku,
        "Judul Buku": judul_buku,
        "Peminjam": peminjam,
        "Lama Pinjam": lama_pinjam,
        "Total Biaya": total_biaya,
        "Status": status
    }


def tampilkan_daftar_singkat(daftar_data):
    """Menampilkan nomor dan kode buku untuk memilih data."""
    print("\nDAFTAR PEMINJAMAN")
    print("+------+----------------+")
    print("| No   | Kode Buku      |")
    print("+------+----------------+")
    for nomor, data in enumerate(daftar_data, start=1):
        print(f"| {nomor:<4} | {data['Kode Buku']:<14} |")
    print("+------+----------------+")


def tambah_peminjaman():
    """Menambahkan satu atau beberapa data peminjaman ke Excel."""
    print("\n=== TAMBAH PEMINJAMAN BUKU ===")
    print("Ketik 'selesai' pada Kode Buku jika sudah selesai menambah data.\n")

    buat_file_kosong()
    daftar_data = baca_data_excel()
    jumlah_baru = 0

    while True:
        kode_buku = input("Kode Buku: ").strip()
        if kode_buku.lower() == "selesai":
            break
        if not kode_buku:
            print("Kode buku tidak boleh kosong.\n")
            continue

        judul_buku = input_teks_wajib("Judul Buku: ")
        peminjam = input_teks_wajib("Nama Peminjam: ")
        lama_pinjam = input_lama_pinjam()

        data_baru = buat_data_baru(
            kode_buku, judul_buku, peminjam, lama_pinjam
        )
        daftar_data.append(data_baru)
        jumlah_baru += 1

        print(
            f"Data '{judul_buku}' berhasil ditambahkan. "
            f"Biaya: Rp{data_baru['Total Biaya']:,}. "
            f"Status: {data_baru['Status']}.\n"
        )

    if jumlah_baru > 0:
        simpan_data_excel(daftar_data)
        print(f"{jumlah_baru} data baru berhasil disimpan ke Excel.")
    else:
        print("Tidak ada data baru yang ditambahkan.")
        # Jika belum ada file, file Excel tetap dibuat dengan header.
        buat_file_kosong()


def tampilkan_peminjaman():
    """Membaca dan menampilkan seluruh data serta ringkasannya."""
    print("\n=== DAFTAR PEMINJAMAN BUKU ===")

    if not FILE_EXCEL.exists():
        print("File Excel belum tersedia. Silakan tambah data terlebih dahulu.")
        return

    daftar_data = baca_data_excel()
    if not daftar_data:
        print("Belum ada data peminjaman yang tersimpan.")
        return

    lebar = [4, 14, 27, 19, 12, 15, 14]
    garis = "+" + "+".join("-" * (ukuran + 2) for ukuran in lebar) + "+"
    judul_kolom = [
        "No", "Kode Buku", "Judul Buku", "Peminjam",
        "Lama (hari)", "Total Biaya", "Status"
    ]

    print(garis)
    print("|" + "|".join(
        f" {judul:<{ukuran}} "
        for judul, ukuran in zip(judul_kolom, lebar)
    ) + "|")
    print(garis)

    total_biaya = 0
    total_hari = 0
    jumlah_terlambat = 0

    for nomor, data in enumerate(daftar_data, start=1):
        lama_pinjam = data["Lama Pinjam"]
        biaya = lama_pinjam * TARIF_PER_HARI
        status = "TERLAMBAT" if lama_pinjam > 7 else "TEPAT WAKTU"
        isi_baris = [
            str(nomor), data["Kode Buku"], data["Judul Buku"],
            data["Peminjam"], str(lama_pinjam), f"Rp{biaya:,}", status
        ]
        print("|" + "|".join(
            f" {teks[:ukuran]:<{ukuran}} "
            for teks, ukuran in zip(isi_baris, lebar)
        ) + "|")

        total_biaya += biaya
        total_hari += lama_pinjam
        if status == "TERLAMBAT":
            jumlah_terlambat += 1

    print(garis)
    rata_rata = total_hari / len(daftar_data)
    print("RINGKASAN PEMINJAMAN")
    print(f"Total Biaya Peminjaman       : Rp{total_biaya:,}")
    print(f"Rata-rata Lama Pinjam        : {rata_rata:.2f} hari")
    print(f"Jumlah Peminjaman Terlambat  : {jumlah_terlambat}")


def pilih_nomor_data(daftar_data, keperluan):
    """Meminta nomor data yang valid untuk Update atau Delete."""
    while True:
        try:
            nomor = int(input(f"Masukkan No data yang ingin {keperluan}: "))
            if 1 <= nomor <= len(daftar_data):
                return nomor - 1
            print("Nomor tidak ditemukan. Pilih nomor yang tersedia.")
        except ValueError:
            print("Input harus berupa angka.")


def ubah_peminjaman():
    """Mengubah data terpilih dan meminta konfirmasi sebelum menyimpan."""
    print("\n=== UBAH DATA PEMINJAMAN ===")
    daftar_data = baca_data_excel()
    if not daftar_data:
        print("Belum ada data yang dapat diubah.")
        return

    tampilkan_daftar_singkat(daftar_data)
    indeks = pilih_nomor_data(daftar_data, "diubah")
    data_lama = daftar_data[indeks].copy()

    print("Kosongkan input jika data tidak ingin diubah.")
    kode_buku = input(f"Kode Buku [{data_lama['Kode Buku']}]: ").strip()
    judul_buku = input(f"Judul Buku [{data_lama['Judul Buku']}]: ").strip()
    peminjam = input(f"Peminjam [{data_lama['Peminjam']}]: ").strip()
    lama_baru = input(
        f"Lama Pinjam [{data_lama['Lama Pinjam']}]: "
    ).strip()

    if kode_buku:
        data_lama["Kode Buku"] = kode_buku
    if judul_buku:
        data_lama["Judul Buku"] = judul_buku
    if peminjam:
        data_lama["Peminjam"] = peminjam

    if lama_baru:
        while True:
            try:
                nilai_lama = int(lama_baru)
                if nilai_lama < 1:
                    print("Lama pinjam minimal 1 hari.")
                    lama_baru = input("Masukkan lama pinjam baru: ").strip()
                    continue
                data_lama["Lama Pinjam"] = nilai_lama
                break
            except ValueError:
                print("Error: masukkan bilangan bulat positif.")
                lama_baru = input("Masukkan lama pinjam baru: ").strip()
                if not lama_baru:
                    break

    data_lama = buat_data_baru(
        data_lama["Kode Buku"], data_lama["Judul Buku"],
        data_lama["Peminjam"], data_lama["Lama Pinjam"]
    )
    daftar_data[indeks] = data_lama

    konfirmasi = input("Simpan perubahan? (y/n): ").strip().lower()
    if konfirmasi == "y":
        simpan_data_excel(daftar_data)
        print("Data berhasil diperbarui. Biaya dan status sudah dihitung ulang.")
    else:
        print("Perubahan dibatalkan. Data tidak diubah.")


def hapus_peminjaman():
    """Menghapus data berdasarkan nomor dan mengurutkan ulang nomor data."""
    print("\n=== HAPUS DATA PEMINJAMAN ===")
    daftar_data = baca_data_excel()
    if not daftar_data:
        print("Belum ada data yang dapat dihapus.")
        return

    tampilkan_daftar_singkat(daftar_data)
    indeks = pilih_nomor_data(daftar_data, "dihapus")
    data_dihapus = daftar_data[indeks]

    konfirmasi = input(
        f"Yakin menghapus {data_dihapus['Kode Buku']}? (y/n): "
    ).strip().lower()

    if konfirmasi == "y":
        daftar_data.pop(indeks)
        simpan_data_excel(daftar_data)
        print("Data berhasil dihapus. Nomor data sudah diurutkan ulang.")
    else:
        print("Penghapusan dibatalkan.")


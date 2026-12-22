"""Program utama aplikasi peminjaman buku perpustakaan."""

from proses_peminjaman import (
    tambah_peminjaman,
    tampilkan_peminjaman,
    ubah_peminjaman,
    hapus_peminjaman
)


def tampilkan_menu():
    """Menampilkan pilihan menu utama aplikasi."""
    print("\n===============================================")
    print("       SISTEM PEMINJAMAN BUKU PERPUSTAKAAN")
    print("===============================================")
    print("1. Tambah Peminjaman (Create)")
    print("2. Lihat Data Peminjaman (Read)")
    print("3. Ubah Data Peminjaman (Update)")
    print("4. Hapus Data Peminjaman (Delete)")
    print("5. Keluar")
    print("===============================================")


def jalankan_program():
    """Menjalankan menu sampai pengguna memilih keluar."""
    while True:
        tampilkan_menu()
        pilihan = input("Pilih menu [1-5]: ").strip()

        if pilihan == "1":
            tambah_peminjaman()
            input("\nTekan ENTER untuk kembali ke menu...")
        elif pilihan == "2":
            tampilkan_peminjaman()
            input("\nTekan ENTER untuk kembali ke menu...")
        elif pilihan == "3":
            ubah_peminjaman()
            input("\nTekan ENTER untuk kembali ke menu...")
        elif pilihan == "4":
            hapus_peminjaman()
            input("\nTekan ENTER untuk kembali ke menu...")
        elif pilihan == "5":
            print("\nTerima kasih. Program peminjaman buku selesai.")
            break
        else:
            print("Pilihan tidak valid. Silakan masukkan angka 1 sampai 5.")


if __name__ == "__main__":
    jalankan_program()    
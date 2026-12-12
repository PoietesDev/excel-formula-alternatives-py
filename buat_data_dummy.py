from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

    master_produk = pd.DataFrame(
        [
            {"kode_produk": "PRD001", "nama_produk": "Kopi Susu Gula Aren", "kategori": "Minuman", "harga_satuan": 18000},
            {"kode_produk": "PRD002", "nama_produk": "Roti Bakar Coklat", "kategori": "Makanan", "harga_satuan": 15000},
            {"kode_produk": "PRD003", "nama_produk": "Es Teh Manis", "kategori": "Minuman", "harga_satuan": 8000},
            {"kode_produk": "PRD004", "nama_produk": "Nasi Goreng Kampung", "kategori": "Makanan", "harga_satuan": 22000},
            {"kode_produk": "PRD005", "nama_produk": "Gelas Plastik 16oz", "kategori": "Kemasan", "harga_satuan": 1200},
        ]
    )

    penjualan_bulanan = pd.DataFrame(
        [
            {"tanggal": "2026-12-01", "kode_produk": "PRD001", "qty": 3, "total_bayar": 54000, "status_bayar": "Lunas"},
            {"tanggal": "2026-12-01", "kode_produk": " PRD002 ", "qty": 2, "total_bayar": 30000, "status_bayar": "Lunas"},
            {"tanggal": "2026-12-02", "kode_produk": "PRD003", "qty": 5, "total_bayar": 40000, "status_bayar": "Lunas"},
            {"tanggal": "2026-12-02", "kode_produk": "PRD004", "qty": 1, "total_bayar": 22000, "status_bayar": "Pending"},
            {"tanggal": "2026-12-03", "kode_produk": "PRD999", "qty": 2, "total_bayar": 20000, "status_bayar": "Lunas"},
            {"tanggal": "2026-12-03", "kode_produk": "PRD001", "qty": "4", "total_bayar": "72000", "status_bayar": None},
            {"tanggal": "2026-12-04", "kode_produk": "PRD005", "qty": 10, "total_bayar": 12000, "status_bayar": "Lunas"},
        ]
    )

    master_produk.to_excel(DATA_DIR / "master_produk.xlsx", index=False)
    penjualan_bulanan.to_excel(DATA_DIR / "penjualan_bulanan.xlsx", index=False)

    print("Data dummy berhasil dibuat di folder data/:")
    print("- data/master_produk.xlsx")
    print("- data/penjualan_bulanan.xlsx")


if __name__ == "__main__":
    main()
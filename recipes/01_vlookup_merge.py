from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
TRANSAKSI_FILE = BASE_DIR / "data" / "penjualan_bulanan.xlsx"
PRODUK_FILE = BASE_DIR / "data" / "master_produk.xlsx"
OUTPUT_FILE = BASE_DIR / "output" / "01_penjualan_lengkap.xlsx"


def main() -> None:
    if not TRANSAKSI_FILE.exists():
        raise FileNotFoundError(f"File tidak ditemukan: {TRANSAKSI_FILE}")
    if not PRODUK_FILE.exists():
        raise FileNotFoundError(f"File tidak ditemukan: {PRODUK_FILE}")

    transaksi = pd.read_excel(TRANSAKSI_FILE, dtype={"kode_produk": str})
    produk = pd.read_excel(PRODUK_FILE, dtype={"kode_produk": str})

    transaksi["kode_produk"] = transaksi["kode_produk"].str.strip()
    produk["kode_produk"] = produk["kode_produk"].str.strip()

    produk_unik = produk.drop_duplicates(subset=["kode_produk"], keep="first")

    hasil = transaksi.merge(
        produk_unik[["kode_produk", "nama_produk", "kategori", "harga_satuan"]],
        on="kode_produk",
        how="left",
    )

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    hasil.to_excel(OUTPUT_FILE, index=False)

    belum_terdaftar = hasil["nama_produk"].isna().sum()
    print(f"Berhasil disimpan ke: {OUTPUT_FILE}")
    print(f"Total baris diproses: {len(hasil)} | Kode belum terdaftar: {belum_terdaftar}")


if __name__ == "__main__":
    main()

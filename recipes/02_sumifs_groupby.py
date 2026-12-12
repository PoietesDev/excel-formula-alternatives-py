from pathlib import Path
import pandas as pd

BASE_DIR = Path(__file__).resolve().parent.parent
INPUT_FILE = BASE_DIR / "output" / "01_penjualan_lengkap.xlsx"
OUTPUT_FILE = BASE_DIR / "output" / "02_rekap_sumifs.xlsx"


def main() -> None:
    if not INPUT_FILE.exists():
        raise FileNotFoundError(
            f"File sumber belum ada: {INPUT_FILE}. Jalankan 01_vlookup_merge.py dulu."
        )

    df = pd.read_excel(INPUT_FILE)

    df["kategori"] = df["kategori"].fillna("Tanpa Kategori")
    df["status_bayar"] = df["status_bayar"].fillna("Tidak Diketahui")

    df["qty"] = pd.to_numeric(df["qty"], errors="coerce").fillna(0)
    df["total_bayar"] = pd.to_numeric(df["total_bayar"], errors="coerce").fillna(0)

    rekap = (
        df.groupby(["kategori", "status_bayar"], as_index=False)
        .agg(
            jumlah_transaksi=("kode_produk", "count"),
            total_qty=("qty", "sum"),
            total_omzet=("total_bayar", "sum"),
        )
        .sort_values(by="total_omzet", ascending=False)
    )

    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)
    rekap.to_excel(OUTPUT_FILE, index=False)

    print(f"Rekap berhasil disimpan ke: {OUTPUT_FILE}")
    print(rekap.to_string(index=False))


if __name__ == "__main__":
    main()

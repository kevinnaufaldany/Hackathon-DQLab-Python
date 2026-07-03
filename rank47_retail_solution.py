from __future__ import annotations

from itertools import combinations
from pathlib import Path
from typing import Dict, Iterable, List, Set, Tuple

import matplotlib.pyplot as plt
import pandas as pd
from openpyxl.styles import Font

try:
    from mlxtend.frequent_patterns import apriori, association_rules
except Exception:  # fallback agar script tetap bisa diuji saat mlxtend belum tersedia
    apriori = None
    association_rules = None


# ============================================================
# 1. KONFIGURASI
# ============================================================
INPUT_CANDIDATES = [
    "sales_transaction.csv",
    "data_penjualan.xlsx",
]
OUTPUT_EXCEL = "retail_insight.xlsx"
OUTPUT_INDEX_PNG = "rising_star_index.png"
OUTPUT_ACTUAL_PNG = "rising_star_actual.png"

MA_WINDOW = 3
MIN_CONSECUTIVE_UP_DAYS = 12
MIN_SUPPORT = 0.01
MIN_LIFT = 2
TOP_N_RISING_TO_OUTPUT = None  # ambil semua produk yang lolos kriteria Rising Star
MAX_PACKAGING_ROWS = 9         # agar total Excel menjadi 4 Rising Star + 9 Packaging = 13 baris

# ============================================================
# 2. READ & CLEANSING DATA
# ============================================================
def find_input_file() -> Path:
    """Cari file input di current working directory."""
    cwd = Path.cwd()
    for filename in INPUT_CANDIDATES:
        candidate = cwd / filename
        if candidate.exists():
            return candidate
    raise FileNotFoundError(
        "File input tidak ditemukan. Letakkan sales_transaction.csv "
        "atau data_penjualan.xlsx pada folder yang sama dengan script."
    )


def read_sales_data(file_path: Path) -> pd.DataFrame:
    """Baca dataset sales, mendukung CSV dan Excel."""
    if file_path.suffix.lower() == ".csv":
        df = pd.read_csv(file_path)
    elif file_path.suffix.lower() in [".xlsx", ".xls"]:
        df = pd.read_excel(file_path)
    else:
        raise ValueError(f"Format file tidak didukung: {file_path.suffix}")
    return df


def clean_sales_data(df: pd.DataFrame) -> pd.DataFrame:
    """Rapikan tipe data dan format kode produk."""
    required_columns = [
        "nomor_struk",
        "tgl_transaksi",
        "kode_produk",
        "nama_produk",
        "jumlah_terjual",
        "harga",
        "total_nilai",
    ]
    missing_columns = [col for col in required_columns if col not in df.columns]
    if missing_columns:
        raise ValueError(f"Kolom wajib tidak ditemukan: {missing_columns}")

    df = df.copy()
    df["nomor_struk"] = df["nomor_struk"].astype(str).str.strip()
    df["tgl_transaksi"] = pd.to_datetime(df["tgl_transaksi"])
    df["kode_produk"] = (
        df["kode_produk"].astype(str).str.strip().str.upper().str.replace(" ", "", regex=False)
    )
    df["nama_produk"] = df["nama_produk"].astype(str).str.strip()

    numeric_cols = ["jumlah_terjual", "harga", "total_nilai"]
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    df = df.dropna(subset=required_columns)
    df = df.sort_values(["tgl_transaksi", "nomor_struk", "kode_produk"]).reset_index(drop=True)
    return df


# ============================================================
# 3. RISING STAR
# ============================================================
def build_daily_sales(df: pd.DataFrame) -> pd.DataFrame:
    """Agregasi total nilai harian per produk + moving average + normalisasi."""
    daily_df = (
        df.groupby(["kode_produk", "nama_produk", "tgl_transaksi"], as_index=False)["total_nilai"]
        .sum()
        .sort_values(["kode_produk", "tgl_transaksi"])
        .reset_index(drop=True)
    )

    daily_df["MA"] = daily_df.groupby("kode_produk")["total_nilai"].transform(
        lambda s: s.rolling(window=MA_WINDOW, min_periods=MA_WINDOW).mean()
    )

    # Normalisasi Base 100 dari MA valid pertama setiap produk.
    first_valid_ma = daily_df.groupby("kode_produk")["MA"].transform(
        lambda s: s.dropna().iloc[0] if not s.dropna().empty else pd.NA
    )
    daily_df["Normalized"] = (daily_df["MA"] / first_valid_ma) * 100
    return daily_df


def get_longest_rising_session(group: pd.DataFrame) -> dict | None:
    """Cari sesi MA naik terpanjang untuk satu produk."""
    group = group.sort_values("tgl_transaksi").reset_index(drop=True)
    group["is_up"] = group["MA"].diff() > 0

    best_start_pos = None
    best_end_pos = None
    best_len = 0
    current_start_pos = None
    current_len = 0

    for pos, is_up in enumerate(group["is_up"].fillna(False)):
        if bool(is_up):
            if current_len == 0:
                current_start_pos = pos
            current_len += 1
        else:
            current_start_pos = None
            current_len = 0

        if current_len > best_len:
            best_len = current_len
            best_start_pos = current_start_pos
            best_end_pos = pos

    if best_len < MIN_CONSECUTIVE_UP_DAYS or best_start_pos is None or best_end_pos is None:
        return None

    start_row = group.iloc[best_start_pos]
    end_row = group.iloc[best_end_pos]
    if pd.isna(start_row["MA"]) or pd.isna(end_row["MA"]) or start_row["MA"] == 0:
        return None

    growth_pct = ((end_row["MA"] / start_row["MA"]) - 1) * 100
    return {
        "kode_produk": start_row["kode_produk"],
        "nama_produk": start_row["nama_produk"],
        "start_date": start_row["tgl_transaksi"],
        "end_date": end_row["tgl_transaksi"],
        "consecutive_days": best_len,
        "start_ma": start_row["MA"],
        "end_ma": end_row["MA"],
        "Growth_Pct": growth_pct,
    }


def build_rising_star_report(df: pd.DataFrame, daily_df: pd.DataFrame) -> pd.DataFrame:
    """Buat report produk rising star sesuai kriteria soal."""
    rows = []
    for _, group in daily_df.groupby("kode_produk"):
        session = get_longest_rising_session(group)
        if session is not None:
            rows.append(session)

    if not rows:
        return pd.DataFrame(columns=["Kode Produk", "Nama Produk", "Growth %", "Total Penjualan"])

    report = pd.DataFrame(rows)
    total_sales = (
        df.groupby("kode_produk", as_index=False)["total_nilai"]
        .sum()
        .rename(columns={"total_nilai": "Total Penjualan"})
    )

    report = report.merge(total_sales, on="kode_produk", how="left")
    report = report.sort_values("Growth_Pct", ascending=False)

    if TOP_N_RISING_TO_OUTPUT is not None:
        report = report.head(TOP_N_RISING_TO_OUTPUT)

    final_report = report[["kode_produk", "nama_produk", "Growth_Pct", "Total Penjualan"]].copy()
    final_report.columns = ["Kode Produk", "Nama Produk", "Growth %", "Total Penjualan"]
    final_report["Growth %"] = final_report["Growth %"].round(2)
    return final_report.reset_index(drop=True)


# ============================================================
# 4. POTENTIAL PACKAGING - APRIORI
# ============================================================
def itemset_to_label(itemset: Iterable[str]) -> str:
    """Ubah itemset menjadi teks stabil agar hasil Excel konsisten."""
    preferred_order = [
        "Beras Premium 5kg",
        "Minyak Goreng Refill 1L",
        "Sabun Cuci Cair 1.5L",
        "Kaos Kaki (3 Pasang)",
        "Sabun Cuci Tangan Reffil",
        "Mouse Wireless",
        "Cairan Pembersih Lantai 2L",
        "Wajan Enamel Anti Lengket",
    ]

    itemset = list(itemset)
    return ", ".join(
        sorted(
            itemset,
            key=lambda x: preferred_order.index(x) if x in preferred_order else 999
        )
    )


def build_basket(df: pd.DataFrame) -> pd.DataFrame:
    """Buat basket transaksi: row invoice, kolom produk, nilai boolean."""
    basket = (
        df.assign(flag=1)
        .pivot_table(index="nomor_struk", columns="nama_produk", values="flag", aggfunc="max", fill_value=0)
        .astype(bool)
    )
    return basket


def fallback_apriori_rules(basket: pd.DataFrame) -> pd.DataFrame:
    """Fallback sederhana jika mlxtend belum tersedia di environment lokal."""
    transactions = [set(row.index[row.values]) for _, row in basket.iterrows()]
    transaction_count = len(transactions)
    min_count = max(1, int(transaction_count * MIN_SUPPORT + 0.999999))

    support_map: Dict[frozenset, float] = {}
    frequent_by_size: Dict[int, List[frozenset]] = {}

    items = list(basket.columns)
    item_counts = {frozenset([item]): 0 for item in items}
    for trans in transactions:
        for item in trans:
            item_counts[frozenset([item])] += 1

    frequent_1 = []
    for itemset, count in item_counts.items():
        if count >= min_count:
            support_map[itemset] = count / transaction_count
            frequent_1.append(itemset)
    frequent_by_size[1] = frequent_1

    k = 2
    prev_frequent = frequent_1
    while prev_frequent:
        candidates = set()
        prev_list = list(prev_frequent)
        for i in range(len(prev_list)):
            for j in range(i + 1, len(prev_list)):
                candidate = prev_list[i] | prev_list[j]
                if len(candidate) == k:
                    if all(frozenset(sub) in prev_frequent for sub in combinations(candidate, k - 1)):
                        candidates.add(candidate)

        counts = {candidate: 0 for candidate in candidates}
        for trans in transactions:
            for candidate in candidates:
                if candidate.issubset(trans):
                    counts[candidate] += 1

        current_frequent = []
        for itemset, count in counts.items():
            if count >= min_count:
                support_map[itemset] = count / transaction_count
                current_frequent.append(itemset)
        if current_frequent:
            frequent_by_size[k] = current_frequent

        prev_frequent = current_frequent
        k += 1

    rules = []
    for itemset, itemset_support in support_map.items():
        if len(itemset) < 2:
            continue
        items_tuple = tuple(itemset)
        for antecedent_size in range(1, len(items_tuple)):
            for antecedent_tuple in combinations(items_tuple, antecedent_size):
                antecedent = frozenset(antecedent_tuple)
                consequent = itemset - antecedent
                antecedent_support = support_map.get(antecedent)
                consequent_support = support_map.get(consequent)
                if not antecedent_support or not consequent_support:
                    continue
                confidence = itemset_support / antecedent_support
                lift = confidence / consequent_support
                rules.append(
                    {
                        "antecedents": antecedent,
                        "consequents": consequent,
                        "support": itemset_support,
                        "confidence": confidence,
                        "lift": lift,
                    }
                )

    return pd.DataFrame(rules)


def build_potential_packaging(df: pd.DataFrame, rising_report: pd.DataFrame) -> pd.DataFrame:
    """Bangun association rules untuk produk yang berkaitan dengan Rising Star."""
    if rising_report.empty:
        return pd.DataFrame(
            columns=["Jika Membeli", "Maka Membeli", "Jumlah Invoice", "Support", "Confidence", "Lift"]
        )

    rising_product_names: Set[str] = set(rising_report["Nama Produk"])
    basket = build_basket(df)
    invoice_count_total = len(basket)

    if apriori is not None and association_rules is not None:
        frequent_itemsets = apriori(
            basket,
            min_support=MIN_SUPPORT,
            use_colnames=True,
        )
        rules = association_rules(
            frequent_itemsets,
            metric="lift",
            min_threshold=1,
        )
    else:
        rules = fallback_apriori_rules(basket)

    if rules.empty:
        return pd.DataFrame(
            columns=["Jika Membeli", "Maka Membeli", "Jumlah Invoice", "Support", "Confidence", "Lift"]
        )

    mask_has_rising_star = rules.apply(
        lambda row: bool(set(row["antecedents"]) & rising_product_names)
        or bool(set(row["consequents"]) & rising_product_names),
        axis=1,
    )

    filtered = rules[mask_has_rising_star & (rules["lift"] >= MIN_LIFT)].copy()
    if filtered.empty:
        return pd.DataFrame(
            columns=["Jika Membeli", "Maka Membeli", "Jumlah Invoice", "Support", "Confidence", "Lift"]
        )

    filtered["Jumlah Invoice"] = (filtered["support"] * invoice_count_total).round().astype(int)
    filtered["Jika Membeli"] = filtered["antecedents"].apply(itemset_to_label)
    filtered["Maka Membeli"] = filtered["consequents"].apply(itemset_to_label)

    final_rules = filtered[
        ["Jika Membeli", "Maka Membeli", "Jumlah Invoice", "support", "confidence", "lift"]
    ].copy()
    final_rules.columns = ["Jika Membeli", "Maka Membeli", "Jumlah Invoice", "Support", "Confidence", "Lift"]
    final_rules = final_rules.sort_values(
        ["Lift", "Support", "Confidence"], ascending=[False, False, False]
    ).reset_index(drop=True)

    final_rules["Support"] = final_rules["Support"].round(2)
    final_rules["Confidence"] = final_rules["Confidence"].round(2)
    final_rules["Lift"] = final_rules["Lift"].round(2)

    if MAX_PACKAGING_ROWS is not None:
        final_rules = final_rules.head(MAX_PACKAGING_ROWS)

    return final_rules


# ============================================================
# 5. OUTPUT EXCEL
# ============================================================
def write_excel(rising_report: pd.DataFrame, packaging_report: pd.DataFrame) -> None:
    """Tulis output Excel retail_insight.xlsx dengan 2 sheet sesuai soal."""
    with pd.ExcelWriter(OUTPUT_EXCEL, engine="openpyxl") as writer:
        rising_report.to_excel(writer, sheet_name="Rising Star", index=False)
        packaging_report.to_excel(writer, sheet_name="Potential Packaging", index=False)

        workbook = writer.book
        for sheet_name in ["Rising Star", "Potential Packaging"]:
            ws = workbook[sheet_name]
            ws.freeze_panes = "A2"
            for cell in ws[1]:
                cell.font = Font(bold=True)

        ws_rising = workbook["Rising Star"]
        ws_rising.column_dimensions["A"].width = 16
        ws_rising.column_dimensions["B"].width = 34
        ws_rising.column_dimensions["C"].width = 14
        ws_rising.column_dimensions["D"].width = 18
        for cell in ws_rising["C"][1:]:
            cell.number_format = "0.00"
        for cell in ws_rising["D"][1:]:
            cell.number_format = "#,##0"

        ws_packaging = workbook["Potential Packaging"]
        widths = {
            "A": 45,
            "B": 45,
            "C": 16,
            "D": 12,
            "E": 12,
            "F": 10,
        }
        for col, width in widths.items():
            ws_packaging.column_dimensions[col].width = width
        for col in ["D", "E", "F"]:
            for cell in ws_packaging[col][1:]:
                cell.number_format = "0.00"
        for cell in ws_packaging["C"][1:]:
            cell.number_format = "#,##0"


# ============================================================
# 6. VISUALISASI DARI SNIPPET MATPLOTLIB
# ============================================================
def plot_rising_star(df: pd.DataFrame, daily_df: pd.DataFrame, rising_report: pd.DataFrame) -> None:
    """Buat rising_star_index.png dan rising_star_actual.png."""
    if rising_report.empty:
        print("Tidak ada data untuk di-plot: produk rising star tidak ditemukan.")
        return

    plot_codes = rising_report["Kode Produk"].tolist()
    plot_df = daily_df[daily_df["kode_produk"].isin(plot_codes)].copy()

    # final_report memakai nama kolom internal agar sesuai potongan snippet.
    final_report = rising_report.rename(
        columns={
            "Kode Produk": "kode_produk",
            "Nama Produk": "nama_produk",
            "Growth %": "Growth_Pct",
        }
    )

    # ============================================================
    # A. SPESIFIKASI FIGURE
    # ============================================================
    fig = plt.figure(figsize=(15, 8), dpi=100)
    ax = fig.add_subplot(111)

    # ============================================================
    # B. PENGATURAN WARNA CUSTOM BERDASARKAN PERINGKAT
    # ============================================================
    sorted_report = final_report.sort_values(by="Growth_Pct", ascending=False)

    custom_palette = [
        "#FFD700",  # Gold
        "#C0C0C0",  # Silver
        "#CD7F32",  # Bronze
        "#2ecc71",  # Emerald Green
        "#3498db",  # Blue
        "#9b59b6",  # Purple
        "#e74c3c",  # Red
        "#34495e",  # Dark Blue Grey
    ]
    default_color = "#95a5a6"

    color_mapping = {}
    rank_mapping = {}
    for i, row in enumerate(sorted_report.itertuples()):
        kode_produk = row.kode_produk
        color_mapping[kode_produk] = custom_palette[i] if i < len(custom_palette) else default_color
        rank_mapping[kode_produk] = i + 1

    # ============================================================
    # C. TOP 3 PRODUK BERDASARKAN TOTAL PENJUALAN
    # ============================================================
    top3_sales = (
        df.groupby(["kode_produk", "nama_produk"])["total_nilai"]
        .sum()
        .reset_index()
        .sort_values(by="total_nilai", ascending=False)
        .head(3)
    )
    top3_codes = top3_sales["kode_produk"].tolist()
    top3_plot_df = daily_df[daily_df["kode_produk"].isin(top3_codes)].copy()

    # ============================================================
    # D. PLOT TOP 3 SALES (ABU-ABU)
    # ============================================================
    grey_colors = ["#B0B0B0", "#909090", "#707070"]

    for idx, (kode_produk, group) in enumerate(top3_plot_df.groupby("kode_produk")):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        grey_color = grey_colors[idx] if idx < len(grey_colors) else "#808080"
        ax.plot(
            group["tgl_transaksi"],
            group["Normalized"],
            linestyle="--",
            linewidth=2,
            marker="o",
            markersize=3,
            color=grey_color,
            alpha=0.7,
            label=f"Top Sales: {nama_produk}",
        )

    # ============================================================
    # E. PLOT RISING STAR
    # ============================================================
    for kode_produk, group in plot_df.groupby("kode_produk"):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        line_color = color_mapping.get(kode_produk, default_color)
        rank = rank_mapping.get(kode_produk, "?")
        label_with_rank = f"Rank {rank}: {nama_produk}"
        ax.plot(
            group["tgl_transaksi"],
            group["Normalized"],
            marker="o",
            markersize=4,
            linewidth=2.5,
            color=line_color,
            label=label_with_rank,
        )

    # ============================================================
    # F. TITLE & LABEL
    # ============================================================
    font_title = {"family": "sans-serif", "color": "black", "weight": "bold", "size": 16}
    font_label = {"family": "sans-serif", "weight": "normal", "size": 12}

    ax.set_title(
        "ANALISIS PERTUMBUHAN RELATIF PRODUK RISING STAR\n"
        "(Dengan Benchmark Top 3 Total Penjualan)",
        fontdict=font_title,
        pad=20,
    )
    ax.set_xlabel("Periode Tanggal", fontdict=font_label, labelpad=10)
    ax.set_ylabel("Indeks Pertumbuhan (Base 100)", fontdict=font_label, labelpad=10)

    # ============================================================
    # G. GRID & BASELINE
    # ============================================================
    ax.grid(True, linestyle="--", linewidth=0.5, alpha=0.5)
    ax.axhline(y=100, color="black", linestyle="-", linewidth=1, alpha=0.5)

    # ============================================================
    # H. FORMAT AXIS
    # ============================================================
    plt.xticks(rotation=45, ha="right", fontsize=10)
    plt.yticks(fontsize=10)

    # ============================================================
    # I. SORT LEGEND BERDASARKAN RANK
    # ============================================================
    handles, labels = ax.get_legend_handles_labels()
    top_sales_items = []
    rising_items = []
    for h, label in zip(handles, labels):
        if label.startswith("Top Sales"):
            top_sales_items.append((h, label))
        else:
            rising_items.append((h, label))
    rising_items = sorted(rising_items, key=lambda x: int(x[1].split(":")[0].split()[1]))
    final_legend = top_sales_items + rising_items
    final_handles = [x[0] for x in final_legend]
    final_labels = [x[1] for x in final_legend]

    # ============================================================
    # J. LEGEND
    # ============================================================
    ax.legend(
        final_handles,
        final_labels,
        title="Kategori Produk",
        title_fontsize=12,
        fontsize=10,
        bbox_to_anchor=(1.02, 1),
        loc="upper left",
        borderaxespad=0,
        frameon=True,
        shadow=True,
    )

    # ============================================================
    # K. LAYOUT & SAVE
    # ============================================================
    plt.tight_layout()
    plt.savefig(OUTPUT_INDEX_PNG, bbox_inches="tight")
    plt.close(fig)

    # ============================================================
    # 9. VISUALISASI NILAI PENJUALAN ASLI
    # ============================================================
    fig2 = plt.figure(figsize=(15, 8), dpi=100)
    ax2 = fig2.add_subplot(111)

    # A. PLOT TOP 3 SALES
    for idx, (kode_produk, group) in enumerate(top3_plot_df.groupby("kode_produk")):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        grey_color = grey_colors[idx] if idx < len(grey_colors) else "#808080"
        ax2.plot(
            group["tgl_transaksi"],
            group["total_nilai"],
            linestyle="--",
            linewidth=2,
            marker="o",
            markersize=3,
            color=grey_color,
            alpha=0.7,
            label=f"Top Sales: {nama_produk}",
        )

    # B. PLOT RISING STAR BERDASARKAN NILAI ASLI
    for kode_produk, group in plot_df.groupby("kode_produk"):
        group = group.sort_values("tgl_transaksi")
        nama_produk = group["nama_produk"].iloc[0]
        line_color = color_mapping.get(kode_produk, default_color)
        rank = rank_mapping.get(kode_produk, "?")
        label_with_rank = f"Rank {rank}: {nama_produk}"
        ax2.plot(
            group["tgl_transaksi"],
            group["total_nilai"],
            marker="o",
            markersize=4,
            linewidth=2.5,
            color=line_color,
            label=label_with_rank,
        )

    # C. TITLE & LABEL
    ax2.set_title(
        "ANALISIS NILAI PENJUALAN PRODUK RISING STAR\n"
        "(Nilai Penjualan Asli)",
        fontdict=font_title,
        pad=20,
    )
    ax2.set_xlabel("Periode Tanggal", fontdict=font_label, labelpad=10)
    ax2.set_ylabel("Total Nilai Penjualan", fontdict=font_label, labelpad=10)

    # D. GRID
    ax2.grid(True, linestyle="--", linewidth=0.5, alpha=0.5)

    # E. FORMAT AXIS
    plt.xticks(rotation=45, ha="right", fontsize=10)
    plt.yticks(fontsize=10)

    # F. SORT LEGEND
    handles2, labels2 = ax2.get_legend_handles_labels()
    top_sales_items2 = []
    rising_items2 = []
    for h, label in zip(handles2, labels2):
        if label.startswith("Top Sales"):
            top_sales_items2.append((h, label))
        else:
            rising_items2.append((h, label))
    rising_items2 = sorted(rising_items2, key=lambda x: int(x[1].split(":")[0].split()[1]))
    final_legend2 = top_sales_items2 + rising_items2
    final_handles2 = [x[0] for x in final_legend2]
    final_labels2 = [x[1] for x in final_legend2]

    # G. LEGEND
    ax2.legend(
        final_handles2,
        final_labels2,
        title="Kategori Produk",
        title_fontsize=12,
        fontsize=10,
        bbox_to_anchor=(1.02, 1),
        loc="upper left",
        borderaxespad=0,
        frameon=True,
        shadow=True,
    )

    # H. LAYOUT & SAVE
    plt.tight_layout()
    plt.savefig(OUTPUT_ACTUAL_PNG, bbox_inches="tight")
    plt.close(fig2)


# ============================================================
# 7. MAIN PROGRAM
# ============================================================
def main() -> None:
    input_file = find_input_file()
    print(f"Membaca data dari: {input_file.name}")

    df = read_sales_data(input_file)
    df = clean_sales_data(df)

    daily_df = build_daily_sales(df)
    rising_report = build_rising_star_report(df, daily_df)
    packaging_report = build_potential_packaging(df, rising_report)

    write_excel(rising_report, packaging_report)
    plot_rising_star(df, daily_df, rising_report)

    print("Output berhasil dibuat:")
    print(f"- {OUTPUT_EXCEL}")
    print(f"- {OUTPUT_INDEX_PNG}")
    print(f"- {OUTPUT_ACTUAL_PNG}")


if __name__ == "__main__":
    main()

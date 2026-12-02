
import streamlit as st
import pandas as pd
import plotly.express as px
import sqlite3
import json
from datetime import datetime
from pathlib import Path

# =========================================================
# KONFIGURASI APLIKASI
# =========================================================
st.set_page_config(
    page_title="PT Marra Multi Sukses | Dashboard Penjualan",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "marra_dashboard.db"
CSS_PATH = BASE_DIR / "style.css"

# Akun DEMO. Ganti dan gunakan autentikasi aman sebelum aplikasi produksi.
USERS = {
    "admin@marra.co.id": {
        "password": "marra123",
        "role": "admin",
        "name": "Admin"
    },
    "staff@marra.co.id": {
        "password": "staff123",
        "role": "staff",
        "name": "Staff"
    },
    "admin": {
        "password": "marra123",
        "role": "admin",
        "name": "Admin"
    },
}


def load_css():
    if CSS_PATH.exists():
        st.markdown(
            f"<style>{CSS_PATH.read_text(encoding='utf-8')}</style>",
            unsafe_allow_html=True
        )


load_css()

# =========================================================
# DATABASE SQLITE
# =========================================================
def get_connection():
    return sqlite3.connect(DB_PATH, check_same_thread=False)


def init_db():
    with get_connection() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS datasets (
                dataset_name TEXT PRIMARY KEY,
                data_json TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
        """)


def save_dataset(name, dataframe):
    clean_df = dataframe.copy().astype(object).where(
        pd.notna(dataframe), None
    )

    payload = clean_df.to_json(
        orient="records",
        force_ascii=False,
        date_format="iso"
    )

    now = datetime.now().astimezone().isoformat(timespec="seconds")

    with get_connection() as conn:
        conn.execute("""
            INSERT INTO datasets(dataset_name, data_json, updated_at)
            VALUES (?, ?, ?)
            ON CONFLICT(dataset_name) DO UPDATE SET
                data_json=excluded.data_json,
                updated_at=excluded.updated_at
        """, (name, payload, now))


def load_dataset(name):
    with get_connection() as conn:
        row = conn.execute(
            "SELECT data_json FROM datasets WHERE dataset_name = ?",
            (name,)
        ).fetchone()

    if not row:
        return pd.DataFrame()

    try:
        return pd.DataFrame(json.loads(row[0]))
    except (ValueError, TypeError, json.JSONDecodeError):
        return pd.DataFrame()


def dataset_last_update(name):
    with get_connection() as conn:
        row = conn.execute(
            "SELECT updated_at FROM datasets WHERE dataset_name = ?",
            (name,)
        ).fetchone()

    return row[0] if row else "Belum ada data"


init_db()

# =========================================================
# FUNGSI BANTU DATA
# =========================================================
def normalize_name(value):
    """Normalisasi nama kolom untuk pencocokan lebih fleksibel."""
    return (
        str(value).strip().lower()
        .replace(" ", "_").replace("-", "_")
    )


def find_column(columns, candidates):
    normalized = {
        normalize_name(c): c for c in columns
    }

    normalized_candidates = [
        normalize_name(c) for c in candidates
    ]

    for candidate in normalized_candidates:
        if candidate in normalized:
            return normalized[candidate]

    return None


def to_numeric(series):
    if pd.api.types.is_numeric_dtype(series):
        return pd.to_numeric(
            series, errors="coerce"
        ).fillna(0)

    cleaned = (
        series.astype(str)
        .str.replace("Rp", "", regex=False)
        .str.replace("IDR", "", regex=False)
        .str.replace(" ", "", regex=False)
        .str.replace(".", "", regex=False)
        .str.replace(",", ".", regex=False)
    )

    return pd.to_numeric(
        cleaned, errors="coerce"
    ).fillna(0)


def rupiah(value):
    try:
        return "Rp " + f"{float(value):,.0f}".replace(",", ".")
    except (TypeError, ValueError):
        return "Rp 0"


def format_short(value):
    value = float(value)

    if value >= 1_000_000_000:
        return f"Rp{value / 1_000_000_000:.0f}B"

    elif value >= 1_000_000:
        return f"Rp{value / 1_000_000:.0f}M"

    elif value >= 1_000:
        return f"Rp{value / 1_000:.0f}K"

    return rupiah(value)


def prepare_sales(df, date_col, amount_col, product_col):
    result = df.copy()

    result["_date"] = pd.to_datetime(
        result[date_col],
        errors="coerce",
        dayfirst=True
    )

    result["_amount"] = to_numeric(
        result[amount_col]
    )

    result["_product"] = (
        result[product_col].astype(str).str.strip()
    )

    result = result.dropna(subset=["_date"])

    result = result[
        result["_product"].ne("")
        & result["_product"].ne("nan")
    ]

    result["_month"] = (
        result["_date"].dt.to_period("M").dt.to_timestamp()
    )

    result["_year"] = result["_date"].dt.year

    return result


def upload_to_dataframe(uploaded_file):
    if uploaded_file is None:
        return None

    suffix = Path(uploaded_file.name).suffix.lower()

    if suffix in (".xlsx", ".xls"):
        df = pd.read_excel(uploaded_file)

    elif suffix == ".csv":
        try:
            df = pd.read_csv(
                uploaded_file,
                sep=None,
                engine="python"
            )

        except UnicodeDecodeError:
            uploaded_file.seek(0)

            df = pd.read_csv(
                uploaded_file,
                sep=None,
                engine="python",
                encoding="latin1"
            )

    else:
        st.error(
            "Format tidak didukung. Gunakan Excel .xls, .xlsx, atau CSV."
        )
        return None

    df.columns = [
        str(col).strip() for col in df.columns
    ]

    return df


def format_update(value):
    if not value or value == "Belum ada data":
        return value

    try:
        dt = datetime.fromisoformat(value)
        return dt.strftime(
            "%d-%m-%Y %H:%M:%S %Z"
        ).strip()

    except (ValueError, TypeError):
        return value


def prepare_target(target_df):
    """Baca target dengan header tanggal, product_name, target_sales."""

    required = [
        "tanggal",
        "product_name",
        "target_sales"
    ]

    missing = [
        col for col in required
        if col not in target_df.columns
    ]

    if missing:
        raise ValueError(
            "Kolom target belum lengkap. Kolom yang dibutuhkan: "
            "tanggal, product_name, target_sales. "
            f"Kolom yang belum ditemukan: {', '.join(missing)}"
        )

    result = target_df.copy()

    result["_target_date"] = pd.to_datetime(
        result["tanggal"],
        errors="coerce",
        dayfirst=True
    )

    result["_target_product"] = (
        result["product_name"].astype(str).str.strip()
    )

    result["_target_amount"] = to_numeric(
        result["target_sales"]
    )

    result = result.dropna(
        subset=["_target_date"]
    )

    result = result[
        result["_target_product"].ne("")
        & result["_target_product"].ne("nan")
    ]

    result["_target_month"] = (
        result["_target_date"]
        .dt.to_period("M")
        .dt.to_timestamp()
    )

    result["_target_year"] = (
        result["_target_date"].dt.year
    )

    return result


def render_sidebar_logout():
    """Menampilkan tombol logout di bagian paling bawah sidebar."""

    with st.sidebar:
        st.markdown(
            '<div class="sidebar-spacer"></div>',
            unsafe_allow_html=True
        )

        if st.button(
            "Logout!",
            key="logout_button",
            use_container_width=True
        ):
            for key in [
                "authenticated",
                "email",
                "role",
                "display_name",
                "last_refresh"
            ]:
                st.session_state.pop(key, None)

            st.rerun()


# =========================================================
# LOGIN
# =========================================================
def login_screen():
    st.markdown("""
        <div class="login-brand">
            <div class="marra-logo">mms</div>
            <div class="brand-title">PT MARRA MULTI SUKSES</div>
        </div>

        <div class="login-red-panel">
            <div class="login-heading">
                LOGIN SISTEM DASHBOARD PENJUALAN
            </div>
        </div>
    """, unsafe_allow_html=True)

    left, center, right = st.columns([1, 1.25, 1])

    with center:
        with st.form("login_form"):
            email = st.text_input(
                "Email",
                placeholder="Masukkan email"
            )

            password = st.text_input(
                "Password",
                type="password",
                placeholder="Masukkan password"
            )

            submitted = st.form_submit_button(
                "LOG IN",
                use_container_width=True
            )

        if submitted:
            account = USERS.get(
                email.strip().lower()
            )

            if account and password == account["password"]:
                st.session_state["authenticated"] = True
                st.session_state["email"] = email.strip().lower()
                st.session_state["role"] = account["role"]
                st.session_state["display_name"] = account["name"]

                st.session_state["last_refresh"] = (
                    datetime.now()
                    .astimezone()
                    .isoformat(timespec="seconds")
                )

                st.rerun()

            else:
                st.error(
                    "Email atau password tidak sesuai."
                )

    st.markdown(
        '<div class="login-footer">'
        '© 2026 PT Marra Multi Sukses. All Rights Reserved.'
        '</div>',
        unsafe_allow_html=True,
    )

    with st.expander("Akun demo untuk pengujian"):
        st.write("Admin: admin@marra.co.id / marra123")
        st.write("Staff: staff@marra.co.id / staff123")


if not st.session_state.get("authenticated", False):
    login_screen()
    st.stop()


role = st.session_state.get("role", "staff")


# =========================================================
# SIDEBAR DAN ROLE ACCESS
# =========================================================
with st.sidebar:
    st.markdown("""
        <div class="sidebar-brand">
            <div class="marra-logo sidebar-logo">mms</div>
            <div class="sidebar-brand-text">
                PT MARRA MULTI SUKSES<br>
            </div>
        </div>
    """, unsafe_allow_html=True)

    st.markdown(
        f"<div class='sidebar-user-block'>"
        f"<div class='sidebar-greeting'>Hi, {st.session_state.get('display_name', 'User')}!</div>"
        f"<div class='sidebar-role'>Role: {role.title()}</div>"
        f"</div>",
        unsafe_allow_html=True
    )

    if role == "admin":
        page = st.radio(
            "Menu",
            ["Dashboard", "Input Data"],
            label_visibility="collapsed"
        )

    else:
        page = "Input Data"

        st.markdown(
            '<div class="staff-menu-note">Input Data</div>',
            unsafe_allow_html=True
        )

    # Placeholder filter dashboard di bawah menu sidebar.
    filter_container = st.container()


# =========================================================
# HALAMAN INPUT DATA (ADMIN DAN STAFF)
# =========================================================
if page == "Input Data":

    st.title("Input Data")

    st.write(
        "Unggah file Excel untuk memperbarui data penjualan, stok, atau target."
    )

    st.info(
        "Format utama yang disarankan adalah Excel (.xlsx atau .xls). "
        "Setelah disimpan, data akan digunakan pada Dashboard Admin."
    )

    tab_sales, tab_stock, tab_target = st.tabs(
        [
            "Data Penjualan",
            "Data Stok",
            "Data Target"
        ]
    )

    def input_dataset(
        tab,
        dataset_name,
        heading,
        help_text,
        uploader_key,
        editor_key,
        button_label
    ):

        with tab:
            st.subheader(heading)
            st.caption(help_text)

            uploaded = st.file_uploader(
                "Pilih file Excel (.xlsx / .xls)",
                type=["xlsx", "xls", "csv"],
                key=uploader_key,
                help="File Excel lebih disarankan. CSV masih didukung."
            )

            if uploaded is not None:
                try:
                    data = upload_to_dataframe(uploaded)

                    if data is not None:
                        st.session_state[editor_key] = data

                except Exception as exc:
                    st.error(
                        f"File tidak dapat dibaca: {exc}"
                    )

            if editor_key in st.session_state:
                edited = st.data_editor(
                    st.session_state[editor_key],
                    use_container_width=True,
                    num_rows="dynamic",
                    key=f"{editor_key}_table",
                )

                if st.button(
                    button_label,
                    type="primary",
                    key=f"save_{dataset_name}"
                ):

                    if edited.empty:
                        st.error(
                            "Data kosong. Tidak ada data yang disimpan."
                        )

                    else:
                        save_dataset(
                            dataset_name,
                            edited
                        )

                        st.session_state[editor_key] = edited

                        st.success(
                            f"{len(edited):,} baris "
                            f"{heading.lower()} berhasil disimpan."
                        )

            st.caption(
                f"Data tersimpan: "
                f"{len(load_dataset(dataset_name)):,} baris | "
                f"Terakhir diperbarui: "
                f"{format_update(dataset_last_update(dataset_name))}"
            )

    input_dataset(
        tab_sales,
        "sales",
        "Upload Data Penjualan",
        "Contoh kolom: Tanggal Invoice, No Invoice, Nama Barang, "
        "Nama Client, Grand Total.",
        "sales_upload",
        "sales_editor",
        "Simpan Data Penjualan"
    )

    input_dataset(
        tab_stock,
        "stock",
        "Upload Data Stok",
        "Pastikan file memiliki kolom nama/kode produk "
        "dan jumlah stok terkini.",
        "stock_upload",
        "stock_editor",
        "Simpan Data Stok"
    )

    input_dataset(
        tab_target,
        "target",
        "Upload Data Target",
        "Format target: tanggal, product_name, target_sales. "
        "Target dibandingkan per bulan dan produk.",
        "target_upload",
        "target_editor",
        "Simpan Data Target"
    )

    st.caption(
        "Hak akses Staff dibatasi pada halaman input data. "
        "Menu Dashboard hanya tersedia untuk Admin."
    )


# =========================================================
# HALAMAN DASHBOARD (ADMIN SAJA)
# =========================================================
elif page == "Dashboard" and role == "admin":

    top_left, top_right = st.columns([4, 1])

    with top_left:
        st.title("Sales Performance Dashboard")
        st.caption(
            "Monitoring kinerja penjualan PT Marra Multi Sukses"
        )

    with top_right:
        if st.button(
            "↻ Refresh",
            type="primary",
            use_container_width=True
        ):
            st.session_state["last_refresh"] = (
                datetime.now()
                .astimezone()
                .isoformat(timespec="seconds")
            )

            st.rerun()

    raw_sales = load_dataset("sales")
    raw_stock = load_dataset("stock")
    raw_target = load_dataset("target")

    last_refresh = st.session_state.get(
        "last_refresh",
        "Belum pernah refresh"
    )

    st.caption(
        f"Refresh dashboard terakhir: {format_update(last_refresh)}"
    )

    if raw_sales.empty:
        st.warning(
            "Belum ada data penjualan. Silakan buka Input Data "
            "untuk mengunggah file Excel."
        )

        render_sidebar_logout()
        st.stop()

    columns = list(raw_sales.columns)

    default_date = find_column(
        columns,
        [
            "Tanggal Invoice",
            "Tanggal",
            "Transaction Date",
            "Invoice Date",
            "Date"
        ]
    )

    default_amount = find_column(
        columns,
        [
            "Grand Total",
            "Total",
            "Sales",
            "Sales Amount",
            "Nilai Penjualan"
        ]
    )

    default_product = find_column(
        columns,
        [
            "Nama Barang",
            "Nama Produk",
            "Product",
            "Product Name",
            "Barang"
        ]
    )

    # Kolom penjualan dikenali otomatis dari nama kolom yang umum digunakan.
    date_col = default_date or columns[0]
    amount_col = default_amount or columns[0]
    product_col = default_product or columns[0]

    try:
        sales = prepare_sales(
            raw_sales,
            date_col,
            amount_col,
            product_col
        )

    except Exception as exc:
        st.error(
            f"Data belum dapat diproses: {exc}"
        )

        render_sidebar_logout()
        st.stop()

    if sales.empty:
        st.error(
            "Tidak ada tanggal transaksi valid. "
            "Periksa kolom tanggal pada file."
        )

        render_sidebar_logout()
        st.stop()


    # =====================================================
    # FILTER DASHBOARD - DATE RANGE
    # =====================================================
    with filter_container:

        st.subheader("Filter Dashboard")

        min_date = sales["_date"].min().date()
        max_date = sales["_date"].max().date()

        # Filter tanggal menggunakan rentang tanggal pilihan pengguna.
        date_range = st.date_input(
            "Pilih Rentang Tanggal",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
            key="custom_date_range"
        )

        if isinstance(date_range, (tuple, list)):
            if len(date_range) == 2:
                selected_start_date, selected_end_date = date_range
            elif len(date_range) == 1:
                selected_start_date = selected_end_date = date_range[0]
            else:
                selected_start_date, selected_end_date = min_date, max_date
        else:
            selected_start_date = selected_end_date = date_range

        st.caption(
            f"{selected_start_date.strftime('%d-%m-%Y')} "
            f"s.d. {selected_end_date.strftime('%d-%m-%Y')}"
        )

        products = sorted(
            sales["_product"].dropna().unique().tolist()
        )

        selected_products = st.multiselect(
            "Produk",
            products,
            default=[],
            key="filter_products"
        )

    # Terapkan filter tanggal dan produk ke data penjualan.
    filtered = sales[
        (sales["_date"].dt.date >= selected_start_date)
        & (sales["_date"].dt.date <= selected_end_date)
    ].copy()

    if selected_products:
        filtered = filtered[
            filtered["_product"].isin(selected_products)
        ]

    if filtered.empty:
        st.warning(
            "Data tidak ditemukan untuk periode dan produk yang dipilih."
        )

        render_sidebar_logout()
        st.stop()


    # =====================================================
    # PERHITUNGAN KPI
    # =====================================================
    total_sales = filtered["_amount"].sum()

    total_transactions = len(filtered)

    total_products = filtered["_product"].nunique()

    average_sales = (
        total_sales / total_transactions
        if total_transactions else 0
    )


    # Navigasi halaman dashboard ditempatkan di bagian paling atas.
    overview_tab, sales_tab, rfm_tab, target_tab, stock_tab = st.tabs([
        "Overview", "Sales Trend", "Product RFM", "Target vs Actual", "Stock Monitoring"
    ])

    # Filter tahun menggunakan dropdown agar lebih mudah dipilih.
    available_chart_years = sorted(
        filtered["_year"].dropna().astype(int).unique().tolist()
    )
    year_filter_col, _year_spacer = st.columns([1, 4])
    with year_filter_col:
        selected_chart_year = st.selectbox(
            "Tahun Grafik",
            options=available_chart_years,
            index=0,
            key="dashboard_year_select"
        )

    with overview_tab:
        # =====================================================
        # KPI CARDS
        # =====================================================
        def render_kpi_card(container, label, short_value, full_value):
            with container:
                st.markdown(
                    f"""
                    <div class="compact-kpi">
                        <div class="compact-kpi-label">{label}</div>
                        <div class="compact-kpi-value">{short_value}</div>
                        <div class="compact-kpi-detail">{full_value}</div>
                    </div>
                    """,
                    unsafe_allow_html=True
                )

        k1, k2, k3, k4 = st.columns(4)
        render_kpi_card(k1, "Total Sales", format_short(total_sales), rupiah(total_sales))
        render_kpi_card(k2, "Total Transactions", f"{total_transactions:,}", f"{total_transactions:,} baris")
        render_kpi_card(k3, "Total Products", f"{total_products:,}", f"{total_products:,} produk")
        render_kpi_card(k4, "Average Sales / Baris", format_short(average_sales), rupiah(average_sales))

        # =====================================================
        # RINGKASAN VISUAL OVERVIEW
        # Grafik ditampilkan sebagai preview; detail lengkap tersedia
        # melalui tab Sales Trend, Product RFM, Target vs Actual,
        # dan Stock Monitoring di bagian atas dashboard.
        # =====================================================
        st.markdown("### Ringkasan Kinerja")
        overview_year = filtered[
            filtered["_year"] == selected_chart_year
        ].copy()

        overview_monthly = (
            overview_year.groupby("_month", as_index=False)["_amount"]
            .sum()
            .sort_values("_month")
        )
        overview_monthly["Bulan"] = overview_monthly["_month"].dt.strftime("%b")

        preview_left, preview_right = st.columns(2, gap="medium")

        with preview_left:
            with st.container(border=True):
                st.markdown(f"**Sales Trend — {selected_chart_year}**")
                if not overview_monthly.empty:
                    fig_overview_trend = px.line(
                        overview_monthly,
                        x="Bulan",
                        y="_amount",
                        markers=True,
                        labels={"_amount": "Total Penjualan", "Bulan": "Bulan"}
                    )
                    fig_overview_trend.update_layout(
                        height=245,
                        margin=dict(l=10, r=10, t=15, b=10),
                        showlegend=False
                    )
                    st.plotly_chart(
                        fig_overview_trend,
                        use_container_width=True,
                        config={"displayModeBar": False},
                        key="overview_sales_trend"
                    )
                else:
                    st.info("Belum ada data penjualan untuk tahun ini.")
                st.caption("Pilih tab Sales Trend di atas untuk melihat analisis lengkap.")

        with preview_right:
            with st.container(border=True):
                st.markdown("**Top 5 Products**")
                overview_top_products = (
                    overview_year.groupby("_product", as_index=False)["_amount"]
                    .sum()
                    .sort_values("_amount", ascending=False)
                    .head(5)
                    .sort_values("_amount")
                )
                if not overview_top_products.empty:
                    fig_overview_products = px.bar(
                        overview_top_products,
                        x="_amount",
                        y="_product",
                        orientation="h",
                        labels={"_amount": "Total Penjualan", "_product": "Produk"}
                    )
                    fig_overview_products.update_layout(
                        height=245,
                        margin=dict(l=10, r=10, t=15, b=10),
                        showlegend=False
                    )
                    st.plotly_chart(
                        fig_overview_products,
                        use_container_width=True,
                        config={"displayModeBar": False},
                        key="overview_top_products"
                    )
                else:
                    st.info("Belum ada data produk untuk ditampilkan.")
                st.caption("Pilih tab Sales Trend untuk melihat Top 10 Products.")

        lower_left, lower_right = st.columns(2, gap="medium")

        with lower_left:
            with st.container(border=True):
                st.markdown("**Target vs Actual**")
                if not raw_target.empty:
                    try:
                        overview_target = prepare_target(raw_target)
                        overview_target = overview_target[
                            (overview_target["_target_date"].dt.date >= selected_start_date)
                            & (overview_target["_target_date"].dt.date <= selected_end_date)
                            & (overview_target["_target_date"].dt.year == selected_chart_year)
                        ].copy()
                        if selected_products:
                            overview_target = overview_target[
                                overview_target["_target_product"].isin(selected_products)
                            ]
                        target_total_preview = overview_target["_target_amount"].sum()
                        actual_total_preview = overview_year["_amount"].sum()
                        preview_a, preview_b = st.columns(2, gap="medium")

                        def render_overview_target_kpi(container, label, amount):
                            with container:
                                st.markdown(
                                    f"""
                                    <div class="target-kpi-card overview-target-kpi">
                                        <div class="target-kpi-label">{label}</div>
                                        <div class="target-kpi-value">{format_short(amount)}</div>
                                        <div class="target-kpi-detail">{rupiah(amount)}</div>
                                    </div>
                                    """,
                                    unsafe_allow_html=True
                                )

                        render_overview_target_kpi(
                            preview_a, "Actual Sales", actual_total_preview
                        )
                        render_overview_target_kpi(
                            preview_b, "Target Sales", target_total_preview
                        )
                        achievement = (actual_total_preview / target_total_preview * 100) if target_total_preview else 0
                        st.progress(min(max(achievement / 100, 0.0), 1.0))
                        st.caption(f"Pencapaian target: {achievement:.1f}%")
                    except Exception:
                        st.info("Data target belum dapat diringkas. Periksa format data target.")
                else:
                    st.info("Unggah data target untuk melihat ringkasan pencapaian.")
                st.caption("Pilih tab Target vs Actual untuk melihat grafik dan detail.")

        with lower_right:
            with st.container(border=True):
                st.markdown("**Stock Monitoring**")
                if not raw_stock.empty:
                    preview_stock_product_col = find_column(
                        list(raw_stock.columns),
                        ["Nama Barang", "Nama Produk", "Product", "Product Name", "product_name", "Barang", "SKU", "item_name"]
                    )
                    preview_stock_qty_col = find_column(
                        list(raw_stock.columns),
                        ["Stok", "Stock", "Qty Stock", "Jumlah Stok", "Quantity", "Qty", "On Hand", "stock_qty", "stok_akhir", "jumlah_stok", "quantity_on_hand"]
                    )
                    if preview_stock_product_col and preview_stock_qty_col:
                        preview_stock_qty = to_numeric(raw_stock[preview_stock_qty_col])
                        preview_low_stock = int((preview_stock_qty <= 50).sum())
                        preview_total_stock = int(preview_stock_qty.fillna(0).sum())
                        p1, p2 = st.columns(2)
                        p1.metric("Total Unit Stok", f"{preview_total_stock:,}")
                        p2.metric("Baris Stok Rendah", f"{preview_low_stock:,}")
                        st.caption("Batas stok rendah: 50 unit.")
                    else:
                        st.info("Kolom produk atau jumlah stok belum dikenali.")
                else:
                    st.info("Belum ada data stok yang diunggah.")
                st.caption("Pilih tab Stock Monitoring untuk melihat daftar produk dan status stok.")

        st.markdown("### Detail Data")
        st.caption("Gunakan tab di bagian atas dashboard untuk membuka setiap analisis secara terpisah.")



    with sales_tab:
        # =====================================================
        # SALES TREND
        # =====================================================
        st.divider()

        year_filtered = filtered[filtered["_year"] == selected_chart_year].copy()

        monthly = (
            year_filtered.groupby("_month", as_index=False)["_amount"]
            .sum()
            .sort_values("_month")
        )
        monthly["Month"] = monthly["_month"].dt.strftime("%b")

        st.subheader(f"Sales Trend — {selected_chart_year}")
        fig_trend = px.line(
            monthly, x="Month", y="_amount", markers=True,
            labels={"_amount": "Sales", "Month": "Period"},
            title=f"Monthly Sales Trend {selected_chart_year}"
        )
        fig_trend.update_layout(
            xaxis_title="Month", yaxis_title="Sales Value",
            hovermode="x unified", margin=dict(l=20, r=20, t=45, b=20)
        )
        st.plotly_chart(fig_trend, use_container_width=True)

        with st.expander("Lihat detail Trend Analysis"):
            trend_detail = monthly[["Month", "_amount"]].rename(
                columns={"Month": "Bulan", "_amount": "Total Penjualan"}
            )
            st.dataframe(
                trend_detail, use_container_width=True, hide_index=True,
                column_config={
                    "Total Penjualan": st.column_config.NumberColumn(
                        "Total Penjualan", format="Rp %.0f"
                    )
                }
            )

        # =====================================================
        # TOP 10 PRODUCTS DAN SALES GROWTH
        # =====================================================
        left, right = st.columns(2)

        with left:
            st.subheader("Top 10 Products")
            top_products = (
                year_filtered.groupby("_product", as_index=False)["_amount"]
                .sum().sort_values("_amount", ascending=False).head(10)
            )
            fig_top = px.bar(
                top_products.sort_values("_amount"),
                x="_amount", y="_product", orientation="h",
                labels={"_amount": "Sales", "_product": "Product"},
                title=f"Top 10 Products — {selected_chart_year}"
            )
            fig_top.update_layout(margin=dict(l=10, r=10, t=45, b=10))
            st.plotly_chart(fig_top, use_container_width=True)

        with right:
            st.subheader(f"Sales Growth — {selected_chart_year}")
            growth = monthly.copy()
            growth["Previous Sales"] = growth["_amount"].shift(1)
            growth["Growth (%)"] = (
                (growth["_amount"] - growth["Previous Sales"])
                / growth["Previous Sales"].replace(0, pd.NA)
            ) * 100
            growth["Growth (%)"] = growth["Growth (%)"].fillna(0)
            fig_growth = px.bar(
                growth, x="Month", y="Growth (%)",
                labels={"Growth (%)": "Growth (%)", "Month": "Period"},
                title=f"Month-over-Month Sales Growth — {selected_chart_year}"
            )
            fig_growth.add_hline(y=0, line_dash="dash")
            fig_growth.update_layout(margin=dict(l=10, r=10, t=45, b=10))
            st.plotly_chart(fig_growth, use_container_width=True)

        # Unduh data penjualan sesuai filter tanggal, produk, dan tahun grafik.
        sales_export = year_filtered.drop(
            columns=["_date", "_amount", "_product", "_month", "_year"],
            errors="ignore"
        ).copy()
        sales_csv = sales_export.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "Download Data Penjualan (CSV)",
            data=sales_csv,
            file_name=f"Data_Penjualan_{selected_chart_year}.csv",
            mime="text/csv",
            use_container_width=True,
            key="download_sales_csv"
        )


    with rfm_tab:
        # =====================================================
        # RFM PRODUCT ANALYSIS
        # =====================================================
        st.divider()

        st.header("RFM Product Analysis")

        st.caption(
            "Analisis Recency, Frequency, dan Monetary "
            "untuk mengetahui performa penjualan setiap produk."
        )

        # Cari kolom invoice secara otomatis.
        rfm_invoice_default = find_column(
            list(raw_sales.columns),
            [
                "invoice_id",
                "No Invoice",
                "Invoice ID",
                "Invoice Number",
                "Nomor Invoice",
                "No. Invoice"
            ]
        )

        # Cari kolom Total sebelum PPN terlebih dahulu.
        rfm_amount_default = find_column(
            list(raw_sales.columns),
            [
                "Total",
                "Sales Amount",
                "Nilai Penjualan",
                "Amount",
                "Grand Total"
            ]
        )

        if not rfm_invoice_default:

            st.warning(
                "Kolom invoice_id atau No Invoice belum ditemukan. "
                "RFM membutuhkan nomor invoice untuk menghitung Frequency."
            )

        else:

            # Kolom invoice dan nilai penjualan dideteksi otomatis.
            # Pemetaan manual dihilangkan agar tampilan dashboard lebih ringkas.
            rfm_invoice_col = rfm_invoice_default
            rfm_amount_col = rfm_amount_default or amount_col

            # Gunakan seluruh data penjualan agar RFM tidak berubah
            # hanya karena filter Dashboard berubah.
            rfm_data = sales.copy()

            # Siapkan invoice, produk, dan nilai penjualan.
            rfm_data["_rfm_invoice"] = (
                rfm_data[rfm_invoice_col]
                .astype(str)
                .str.strip()
            )

            rfm_data["_rfm_product"] = (
                rfm_data[product_col]
                .astype(str)
                .str.strip()
            )

            rfm_data["_rfm_amount"] = to_numeric(
                rfm_data[rfm_amount_col]
            )

            # Hilangkan data yang tidak memiliki invoice valid.
            rfm_data = rfm_data[
                rfm_data["_rfm_invoice"].ne("")
                & rfm_data["_rfm_invoice"].ne("nan")
                & rfm_data["_rfm_product"].ne("")
                & rfm_data["_rfm_product"].ne("nan")
            ].copy()

            if rfm_data.empty:

                st.warning(
                    "Tidak ada data valid untuk analisis RFM."
                )

            else:

                # Tanggal acuan menggunakan tanggal terakhir data + 1 hari.
                latest_transaction = rfm_data["_date"].max()

                default_analysis_date = (
                    latest_transaction + pd.Timedelta(days=1)
                ).date()

                analysis_date = st.date_input(
                    "Tanggal Acuan Analisis RFM",
                    value=default_analysis_date,
                    min_value=latest_transaction.date(),
                    key="rfm_analysis_date",
                    help=(
                        "Tanggal acuan digunakan untuk menghitung Recency. "
                        "Default adalah satu hari setelah transaksi terakhir."
                    )
                )

                # Agregasi RFM per produk.
                rfm = (
                    rfm_data.groupby("_rfm_product")
                    .agg(
                        Last_Purchase=("_date", "max"),
                        Frequency=("_rfm_invoice", "nunique"),
                        Monetary=("_rfm_amount", "sum")
                    )
                    .reset_index()
                    .rename(
                        columns={
                            "_rfm_product": "Product"
                        }
                    )
                )

                # Recency: jarak hari sejak transaksi terakhir.
                rfm["Recency"] = (
                    pd.Timestamp(analysis_date)
                    - rfm["Last_Purchase"]
                ).dt.days

                # Pastikan nilai Recency tidak negatif.
                rfm["Recency"] = (
                    rfm["Recency"].clip(lower=0)
                )

                # Fungsi pemberian skor 1-5.
                def calculate_rfm_score(
                    series,
                    higher_is_better=True
                ):

                    count = len(series)

                    if count < 2:
                        return pd.Series(
                            [3] * count,
                            index=series.index,
                            dtype=int
                        )

                    number_of_groups = min(5, count)

                    ranked = series.rank(
                        method="first",
                        ascending=True
                    )

                    if higher_is_better:
                        labels = list(
                            range(1, number_of_groups + 1)
                        )

                    else:
                        labels = list(
                            range(number_of_groups, 0, -1)
                        )

                    return pd.qcut(
                        ranked,
                        q=number_of_groups,
                        labels=labels
                    ).astype(int)

                # Recency lebih kecil = skor lebih tinggi.
                rfm["R_Score"] = calculate_rfm_score(
                    rfm["Recency"],
                    higher_is_better=False
                )

                # Frequency lebih tinggi = skor lebih tinggi.
                rfm["F_Score"] = calculate_rfm_score(
                    rfm["Frequency"],
                    higher_is_better=True
                )

                # Monetary lebih tinggi = skor lebih tinggi.
                rfm["M_Score"] = calculate_rfm_score(
                    rfm["Monetary"],
                    higher_is_better=True
                )

                # Gabungan skor RFM.
                rfm["RFM Score"] = (
                    rfm["R_Score"].astype(str)
                    + rfm["F_Score"].astype(str)
                    + rfm["M_Score"].astype(str)
                )

                rfm["Total Score"] = (
                    rfm["R_Score"]
                    + rfm["F_Score"]
                    + rfm["M_Score"]
                )

                # Segmentasi produk berdasarkan skor RFM.
                def classify_product(row):

                    r = row["R_Score"]
                    f = row["F_Score"]
                    m = row["M_Score"]

                    if r >= 4 and f >= 4 and m >= 4:
                        return "Best Performer"

                    elif r >= 4 and f >= 3:
                        return "Potential"

                    elif r <= 2 and f <= 2:
                        return "At Risk"

                    elif m >= 4:
                        return "High Revenue"

                    elif f >= 4:
                        return "Frequent Seller"

                    else:
                        return "Needs Attention"

                rfm["Product Segment"] = rfm.apply(
                    classify_product,
                    axis=1
                )


                # =================================================
                # RFM SUMMARY
                # =================================================
                st.markdown("#### RFM Summary")

                rc1, rc2, rc3, rc4 = st.columns(4)

                rc1.metric(
                    "Total Products Analyzed",
                    f"{len(rfm):,}"
                )

                rc2.metric(
                    "Average Recency",
                    f"{rfm['Recency'].mean():.1f} hari"
                )

                rc3.metric(
                    "Average Frequency",
                    f"{rfm['Frequency'].mean():.1f} invoice"
                )

                rc4.metric(
                    "Total Monetary",
                    format_short(rfm["Monetary"].sum())
                )


                # =================================================
                # GRAFIK RFM DAN SEGMENTASI PRODUK
                # =================================================
                rfm_score_col, rfm_segment_col = st.columns(2, gap="medium")

                with rfm_score_col:
                    st.markdown("#### Product RFM Score")
                    score_view = (
                        rfm.sort_values("Total Score", ascending=False)
                        .head(15)
                    )
                    fig_rfm = px.bar(
                        score_view,
                        x="Product",
                        y="Total Score",
                        color="Product Segment",
                        title="Top 15 Products Based on RFM Score",
                        labels={
                            "Product": "Product",
                            "Total Score": "Total RFM Score",
                            "Product Segment": "Product Segment"
                        },
                        hover_data=[
                            "Recency", "Frequency", "Monetary", "RFM Score"
                        ]
                    )
                    fig_rfm.update_layout(xaxis_tickangle=-35)
                    st.plotly_chart(fig_rfm, use_container_width=True)

                with rfm_segment_col:
                    st.markdown("#### Product Segmentation")
                    segment_summary = (
                        rfm["Product Segment"].value_counts().reset_index()
                    )
                    segment_summary.columns = [
                        "Product Segment", "Number of Products"
                    ]
                    fig_segment = px.pie(
                        segment_summary,
                        names="Product Segment",
                        values="Number of Products",
                        title="Product Distribution by RFM Segment",
                        hole=0.4
                    )
                    st.plotly_chart(fig_segment, use_container_width=True)

                with st.expander("Lihat detail tabel RFM"):
                    # TABEL HASIL RFM
                    # =================================================
                    st.markdown("#### RFM Product Detail")

                    rfm_display = rfm[
                        [
                            "Product",
                            "Recency",
                            "Frequency",
                            "Monetary",
                            "R_Score",
                            "F_Score",
                            "M_Score",
                            "RFM Score",
                            "Total Score",
                            "Product Segment"
                        ]
                    ].copy()

                    rfm_display = (
                        rfm_display.sort_values(
                            "Total Score",
                            ascending=False
                        )
                    )

                    st.dataframe(
                        rfm_display,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "Product": st.column_config.TextColumn(
                                "Nama Produk"
                            ),
                            "Recency": st.column_config.NumberColumn(
                                "Recency (Hari)",
                                format="%d"
                            ),
                            "Frequency": st.column_config.NumberColumn(
                                "Frequency (Invoice)",
                                format="%d"
                            ),
                            "Monetary": st.column_config.NumberColumn(
                                "Monetary (Rp)",
                                format="Rp %.0f"
                            ),
                            "R_Score": st.column_config.NumberColumn(
                                "R Score",
                                format="%d"
                            ),
                            "F_Score": st.column_config.NumberColumn(
                                "F Score",
                                format="%d"
                            ),
                            "M_Score": st.column_config.NumberColumn(
                                "M Score",
                                format="%d"
                            )
                        }
                    )

                    # Download hasil RFM.
                    csv_rfm = rfm_display.to_csv(
                        index=False
                    ).encode("utf-8-sig")

                    st.download_button(
                        "Download Hasil Analisis RFM (CSV)",
                        data=csv_rfm,
                        file_name="RFM_Product_Analysis.csv",
                        mime="text/csv",
                        use_container_width=True
                    )

                st.caption(
                    "Catatan: RFM dihitung berdasarkan seluruh data "
                    "penjualan yang valid. Frequency menggunakan jumlah "
                    "invoice unik, sedangkan Monetary menggunakan nilai "
                    "Total yang dipilih sebelum PPN jika kolom tersebut tersedia."
                )



    with target_tab:
        # =====================================================
        # TARGET VS ACTUAL SALES
        # =====================================================
        st.divider()

        st.subheader("Target vs Actual Sales")

        if raw_target.empty:

            st.info(
                "Data target belum diunggah. "
                "Unggah file pada Input Data → Data Target."
            )

        else:

            try:

                target_data = prepare_target(
                    raw_target
                )

                # Filter target mengikuti rentang tanggal dan tahun slider Dashboard.
                target_filtered = target_data[
                    (
                        target_data["_target_date"].dt.date
                        >= selected_start_date
                    )
                    & (
                        target_data["_target_date"].dt.date
                        <= selected_end_date
                    )
                    & (target_data["_target_date"].dt.year == selected_chart_year)
                ].copy()

                # Filter produk target mengikuti pilihan produk Dashboard.
                if selected_products:

                    target_filtered = target_filtered[
                        target_filtered["_target_product"].isin(
                            selected_products
                        )
                    ]


                # =================================================
                # RINGKAS TARGET PER BULAN
                # =================================================
                target_monthly = (
                    target_filtered.groupby(
                        "_target_month",
                        as_index=False
                    )["_target_amount"]
                    .sum()
                    .rename(
                        columns={
                            "_target_month": "_month",
                            "_target_amount": "Target Sales"
                        }
                    )
                )


                # =================================================
                # RINGKAS AKTUAL PER BULAN
                # =================================================
                actual_year_filtered = filtered[
                    filtered["_year"] == selected_chart_year
                ].copy()
                actual_monthly = (
                    actual_year_filtered.groupby(
                        "_month",
                        as_index=False
                    )["_amount"]
                    .sum()
                    .rename(
                        columns={
                            "_amount": "Actual Sales"
                        }
                    )
                )


                # =================================================
                # GABUNG TARGET DAN AKTUAL
                # =================================================
                comparison = pd.merge(
                    target_monthly,
                    actual_monthly,
                    on="_month",
                    how="outer"
                ).fillna({
                    "Target Sales": 0,
                    "Actual Sales": 0
                }).sort_values("_month")

                total_target = (
                    comparison["Target Sales"].sum()
                )

                total_actual = (
                    comparison["Actual Sales"].sum()
                )

                achievement = (
                    total_actual / total_target * 100
                    if total_target > 0 else 0
                )

                difference = (
                    total_actual - total_target
                )


                # =================================================
                # TARGET VS ACTUAL KPI CARDS - SIMPLE STYLE
                # Gaya mengikuti referensi: label, angka utama, dan nilai detail.
                def render_target_kpi(container, label, main_value, detail_value):
                    with container:
                        st.markdown(
                            f"""
                            <div class="target-kpi-card">
                                <div class="target-kpi-label">{label}</div>
                                <div class="target-kpi-value">{main_value}</div>
                                <div class="target-kpi-detail">{detail_value}</div>
                            </div>
                            """,
                            unsafe_allow_html=True
                        )

                t1, t2, t3, t4 = st.columns(4)
                render_target_kpi(t1, "Total Target", format_short(total_target), rupiah(total_target))
                render_target_kpi(t2, "Actual Sales", format_short(total_actual), rupiah(total_actual))
                render_target_kpi(t3, "Achievement", f"{achievement:.2f}%", f"{achievement:.2f}% pencapaian")
                render_target_kpi(
                    t4, "Selisih Target", format_short(difference),
                    f"{rupiah(difference)} | {achievement - 100:.2f}% dari target"
                )


                # =====================================================
                # PROGRESS PENCAPAIAN TARGET
                # =================================================
                if total_target <= 0:

                    st.warning(
                        "Total target pada periode/filter yang dipilih "
                        "bernilai nol atau tidak ditemukan. Periksa tanggal "
                        "dan nama produk di file target."
                    )

                else:

                    st.progress(
                        min(
                            max(achievement / 100, 0.0),
                            1.0
                        ),
                        text=(
                            f"Pencapaian target: "
                            f"{achievement:.2f}%"
                        )
                    )


                # =================================================
                # GRAFIK TARGET VS ACTUAL
                # =================================================
                comparison["Tahun"] = comparison["_month"].dt.year
                target_chart_year = selected_chart_year
                comparison_chart = comparison[
                    comparison["Tahun"] == target_chart_year
                ].copy()
                comparison_chart["Periode"] = comparison_chart["_month"].dt.strftime("%b")

                chart_target = comparison_chart.melt(
                    id_vars="Periode",
                    value_vars=[
                        "Target Sales",
                        "Actual Sales"
                    ],
                    var_name="Kategori",
                    value_name="Nilai Penjualan"
                )

                fig_target = px.bar(
                    chart_target,
                    x="Periode",
                    y="Nilai Penjualan",
                    color="Kategori",
                    barmode="group",
                    title=f"Perbandingan Target vs Actual — {target_chart_year}",
                    labels={
                        "Periode": "Periode",
                        "Nilai Penjualan": "Nilai Penjualan (Rp)",
                        "Kategori": "Kategori"
                    }
                )

                st.plotly_chart(
                    fig_target,
                    use_container_width=True
                )


                # =================================================
                # DETAIL TARGET DAN AKTUAL PER BULAN
                # =================================================
                with st.expander("Lihat detail Target dan Actual per Bulan"):
                    detail_comparison = comparison_chart[
                        [
                            "Periode",
                            "Target Sales",
                            "Actual Sales"
                        ]
                    ].copy()

                    detail_comparison["Selisih"] = (
                        detail_comparison["Actual Sales"]
                        - detail_comparison["Target Sales"]
                    )

                    detail_comparison["Achievement (%)"] = (
                        detail_comparison["Actual Sales"]
                        / detail_comparison["Target Sales"].replace(
                            0,
                            pd.NA
                        )
                    ) * 100

                    st.dataframe(
                        detail_comparison,
                        use_container_width=True,
                        hide_index=True,
                        column_config={
                            "Target Sales": st.column_config.NumberColumn(
                                "Target Sales",
                                format="Rp %.0f"
                            ),
                            "Actual Sales": st.column_config.NumberColumn(
                                "Actual Sales",
                                format="Rp %.0f"
                            ),
                            "Selisih": st.column_config.NumberColumn(
                                "Selisih",
                                format="Rp %.0f"
                            ),
                            "Achievement (%)": st.column_config.NumberColumn(
                                "Achievement (%)",
                                format="%.2f%%"
                            )
                        }
                    )


                    # =================================================
                # DIAGNOSTIK NAMA PRODUK TARGET
                # =================================================
                actual_product_names = set(
                    filtered["_product"]
                    .astype(str)
                    .str.strip()
                )

                target_product_names = set(
                    target_filtered["_target_product"]
                    .astype(str)
                    .str.strip()
                )

                unmatched_target_products = sorted(
                    target_product_names - actual_product_names
                )

                if unmatched_target_products:

                    with st.expander(
                        "Periksa nama produk target"
                    ):

                        st.warning(
                            "Sebagian nama produk target tidak ditemukan "
                            "pada data penjualan dengan filter yang sedang "
                            "dipilih. Pastikan penulisan nama produk sama."
                        )

                        st.write(
                            unmatched_target_products[:30]
                        )

            except Exception as exc:

                st.error(
                    f"Data target belum dapat diproses: {exc}"
                )

                st.caption(
                    "Pastikan header Excel target persis: tanggal, "
                    "product_name, target_sales. Kolom tanggal harus "
                    "berisi tanggal yang valid dan target_sales "
                    "harus berupa angka."
                )

                st.write(
                    "Kolom yang terbaca:",
                    raw_target.columns.tolist()
                )



    with stock_tab:
        # =====================================================
        # STOCK MONITORING
        # =====================================================
        # Ambil waktu pembaruan stok dari database sebelum ditampilkan.
        stock_updated = dataset_last_update("stock")

        if not raw_stock.empty:

            stock_columns = list(raw_stock.columns)

            stock_product_col = find_column(
                stock_columns,
                [
                    "Nama Barang",
                    "Nama Produk",
                    "Product",
                    "Product Name",
                    "product_name",
                    "Barang",
                    "SKU",
                    "item_name"
                ]
            )

            stock_qty_col = find_column(
                stock_columns,
                [
                    "Stok",
                    "Stock",
                    "Qty Stock",
                    "Jumlah Stok",
                    "Quantity",
                    "Qty",
                    "On Hand",
                    "stock_qty",
                    "stok_akhir",
                    "jumlah_stok",
                    "quantity_on_hand"
                ]
            )

            if stock_product_col and stock_qty_col:

                stock_view = raw_stock.copy()

                stock_view["_stock_qty"] = to_numeric(
                    stock_view[stock_qty_col]
                )

                stock_view["_stock_product"] = (
                    stock_view[stock_product_col]
                    .astype(str)
                    .str.strip()
                )

                stock_view = stock_view[
                    stock_view["_stock_product"].ne("")
                    & stock_view["_stock_product"].ne("nan")
                ]

                stock_summary = (
                    stock_view.groupby(
                        "_stock_product",
                        as_index=False
                    )["_stock_qty"]
                    .sum()
                )

                threshold = 50  # Batas stok minimum tetap 50 unit.

                stock_summary["Status Stok"] = (
                    stock_summary["_stock_qty"].apply(
                        lambda x: (
                            "Stok Rendah"
                            if x <= threshold
                            else "Aman"
                        )
                    )
                )

                stock_summary = (
                    stock_summary.sort_values("_stock_qty")
                )

                s1, s2, s3 = st.columns(3)

                s1.metric(
                    "Jumlah Produk",
                    f"{stock_summary['_stock_product'].nunique():,}"
                )

                s2.metric(
                    "Total Unit Stok",
                    f"{stock_summary['_stock_qty'].sum():,.0f}"
                )

                s3.metric(
                    "Produk Stok Rendah",
                    f"{(
                        stock_summary['_stock_qty'] <= threshold
                    ).sum():,}"
                )

                stock_display = stock_summary.rename(
                    columns={
                        "_stock_product": "Produk",
                        "_stock_qty": "Jumlah Stok"
                    }
                )

                with st.expander("Lihat detail tabel Stock Monitoring"):
                    st.dataframe(
                        stock_display,
                        use_container_width=True,
                        hide_index=True
                    )

                st.caption(
                    f"Sumber: file stok terakhir diunggah | "
                    f"Terakhir diperbarui: "
                    f"{format_update(stock_updated)}"
                )

            else:

                st.warning(
                    "File stok tersimpan, tetapi nama kolom produk "
                    "atau jumlah stok belum dikenali."
                )

                st.write(
                    "Kolom yang terbaca pada file stok:",
                    stock_columns
                )

                st.caption(
                    "Nama kolom yang dikenali antara lain "
                    "product_name/nama_produk untuk produk dan "
                    "stock/stok/jumlah_stok untuk jumlah stok."
                )

        else:

            st.warning(
                "Data stok belum diunggah. Unggah file Excel pada menu "
                "Input Data → Data Stok."
            )



    with overview_tab:
        # Detail data penjualan diletakkan di Overview agar halaman lain tetap ringkas.
        with st.expander("Lihat Detail Data Penjualan"):
            st.write(f"Jumlah baris setelah filter: {len(filtered):,}")
            st.dataframe(
                filtered.drop(
                    columns=["_date", "_amount", "_product", "_month", "_year"]
                ),
                use_container_width=True
            )
        st.caption(
            f"Data penjualan terakhir diperbarui: "
            f"{format_update(dataset_last_update('sales'))}"
        )


# =========================================================
# AKSES DASHBOARD DITOLAK UNTUK STAFF
# =========================================================
elif page == "Dashboard" and role != "admin":

    st.error(
        "Akses ditolak. Dashboard hanya dapat dibuka oleh Admin."
    )

    render_sidebar_logout()
    st.stop()


# =========================================================
# TOMBOL LOGOUT PALING BAWAH DI SIDEBAR
# =========================================================
render_sidebar_logout()

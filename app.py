"""Generate Sprint OTP Report - single-file Streamlit app (DIB - BMI)."""
import io
import traceback
from datetime import date

import pandas as pd
import streamlit as st


# =========================================================
# A. EXTRACT
# =========================================================
SPRINT_COLUMNS = [
    "recipient", "provider", "divisi", "client_name", "name-u", "masking",
    "content", "send_status", "delivery_status", "messagecount", "service",
    "country", "ref_id", "time_dbrecv", "time_send", "time_sent",
    "time_delivery",
]  # kolom A-Q (17 kolom)

USER_SHEETS = ["MDIN", "IB", "MQRIS"]

_ZIP_MAGIC = b"PK\x03\x04"
_OLE_MAGIC = b"\xd0\xcf\x11\xe0"


def _get_bytes(file) -> bytes:
    """Ambil seluruh isi file upload sebagai bytes (aman dari masalah pointer)."""
    if hasattr(file, "getvalue"):
        return file.getvalue()
    if hasattr(file, "seek"):
        file.seek(0)
    return file.read()


def _file_name(file) -> str:
    return getattr(file, "name", "file")


def _detect_kind(data: bytes) -> str:
    """Deteksi format asli dari isi file, bukan dari ekstensi."""
    head = data[:8]
    if head.startswith(_ZIP_MAGIC):
        return "xlsx"
    if head.startswith(_OLE_MAGIC):
        return "xls"
    return "text"  # CSV / TSV / HTML dll.


def _detect_delimiter(data: bytes) -> str:
    """Pilih delimiter dari baris header (default koma, aman untuk 1 kolom)."""
    first_line = data.split(b"\n", 1)[0].decode("utf-8", errors="ignore")
    counts = {d: first_line.count(d) for d in (",", ";", "\t", "|")}
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else ","


def _read_csv_bytes(data: bytes, name: str) -> pd.DataFrame:
    delimiter = _detect_delimiter(data)
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(
                io.BytesIO(data),
                dtype=str,
                sep=delimiter,
                encoding=encoding,
                keep_default_na=False,
            )
        except UnicodeDecodeError:
            continue
        except Exception as error:
            raise ValueError(
                f"File '{name}' tidak bisa dibaca sebagai Excel maupun CSV "
                f"({error}). Buka di Excel lalu Save As .xlsx."
            ) from error
    raise ValueError(f"Encoding file '{name}' tidak dikenali.")


def _open_excel(data: bytes, kind: str) -> pd.ExcelFile:
    engine = "openpyxl" if kind == "xlsx" else "xlrd"
    return pd.ExcelFile(io.BytesIO(data), engine=engine)


def _clean(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df.fillna("")


def read_sprint_file(file) -> pd.DataFrame:
    """Laporan Sprint: hanya kolom A-Q."""
    data = _get_bytes(file)
    kind = _detect_kind(data)
    if kind == "text":
        df = _read_csv_bytes(data, _file_name(file))
    else:
        df = pd.read_excel(
            io.BytesIO(data),
            dtype=str,
            engine="openpyxl" if kind == "xlsx" else "xlrd",
        )
    df = _clean(df).iloc[:, :17]

    if len(df.columns) == len(SPRINT_COLUMNS):
        lower = [c.lower() for c in df.columns]
        if lower != SPRINT_COLUMNS:
            if "recipient" not in lower:
                df.columns = SPRINT_COLUMNS
            else:
                df.columns = [
                    s if c.lower() == s else c
                    for c, s in zip(df.columns, SPRINT_COLUMNS)
                ]
    if "recipient" not in [c.lower() for c in df.columns]:
        raise ValueError(
            "Kolom 'recipient' tidak ditemukan di file Sprint "
            f"(kolom terbaca: {list(df.columns)})."
        )
    df = df.rename(
        columns={c: "recipient" for c in df.columns if c.lower() == "recipient"}
    )
    return df


def read_user_workbook(file) -> dict:
    """Workbook User MB -> {'MDIN': df, 'IB': df, 'MQRIS': df}."""
    data = _get_bytes(file)
    kind = _detect_kind(data)
    if kind == "text":
        raise ValueError(
            f"File '{_file_name(file)}' bukan workbook Excel (isinya teks/CSV/HTML). "
            "Workbook User MB harus punya 3 sheet: MDIN, IB, MQRIS. "
            "Buka di Excel lalu Save As .xlsx."
        )
    excel = _open_excel(data, kind)
    by_upper = {name.strip().upper(): name for name in excel.sheet_names}
    missing = [s for s in USER_SHEETS if s not in by_upper]
    if missing:
        raise ValueError(
            f"Sheet {missing} tidak ditemukan. Sheet yang ada: {excel.sheet_names}"
        )
    return {
        s: _clean(excel.parse(by_upper[s], dtype=str)) for s in USER_SHEETS
    }


def read_source_file(file) -> pd.DataFrame:
    """Data pendukung (CSV atau Excel, sheet pertama)."""
    data = _get_bytes(file)
    kind = _detect_kind(data)
    if kind == "text":
        return _clean(_read_csv_bytes(data, _file_name(file)))
    return _clean(_open_excel(data, kind).parse(0, dtype=str))


# =========================================================
# B. TRANSFORM
# =========================================================
INDICATORS = [
    "MDINSUCCESS", "MDINREG", "MDINREGNOPAN", "COB",
    "COB_MITRA", "HAJJ", "IB", "MQRIS",
]

# indikator -> (sumber, nama kolom PK)
PK_RULES = {
    "MDINSUCCESS": ("MDIN", "PHONE"),
    "IB": ("IB", "NO_HP"),
    "MQRIS": ("MQRIS", "PHONE"),
    "MDINREG": ("MDINREG", "phone"),
    "MDINREGNOPAN": ("MDINREGNOPAN", "phone"),
    "COB": ("COB", "MOBILE_NUMBER"),
    "COB_MITRA": ("COBMITRA", "phone"),
    "HAJJ": ("HAJJ", "phone"),
}


def normalize_phone(value) -> str:
    """62812.. / 0812.. / +62812.. / 812.. -> 812.. ; kosong jika tidak valid."""
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() in ("", "nan", "none", "null"):
        return ""
    if text.endswith(".0"):  # desimal hasil Excel, mis. "6281234.0"
        text = text[:-2]
    digits = "".join(ch for ch in text if ch.isdigit())
    if digits.startswith("62"):
        digits = digits[2:]
    return digits.lstrip("0")


def _normalize_series(series: pd.Series) -> pd.Series:
    return series.map(normalize_phone)


def _find_column(df: pd.DataFrame, name: str, source: str) -> str:
    for col in df.columns:
        if str(col).strip().lower() == name.lower():
            return col
    raise ValueError(
        f"Kolom PK '{name}' tidak ditemukan di {source}. "
        f"Kolom yang ada: {list(df.columns)}"
    )


def _key_set(df: pd.DataFrame, pk: str, source: str) -> set:
    col = _find_column(df, pk, source)
    keys = set(_normalize_series(df[col]))
    keys.discard("")
    return keys


def build_report(sprint, users, mdinreg, mdinregnopan, cob, cobmitra, hajj):
    sources = {
        "MDIN": users["MDIN"],
        "IB": users["IB"],
        "MQRIS": users["MQRIS"],
        "MDINREG": mdinreg,
        "MDINREGNOPAN": mdinregnopan,
        "COB": cob,
        "COBMITRA": cobmitra,
        "HAJJ": hajj,
    }

    report = sprint.copy()
    report["HP_CUT"] = _normalize_series(report["recipient"])

    diagnostics = {
        "rows_sprint": len(report),
        "recipient_kosong": int((report["HP_CUT"] == "").sum()),
        "sources": {},
    }

    for indicator in INDICATORS:
        source, pk = PK_RULES[indicator]
        keys = _key_set(sources[source], pk, source)
        report[indicator] = report["HP_CUT"].isin(keys).astype(int)
        diagnostics["sources"][indicator] = {
            "sumber": source,
            "pk": pk,
            "baris_sumber": len(sources[source]),
            "nomor_unik_sumber": len(keys),
        }

    report["TOTAL"] = report[INDICATORS].sum(axis=1)

    ordered = list(sprint.columns) + ["HP_CUT"] + INDICATORS + ["TOTAL"]
    return report[ordered], diagnostics


def summarize_report(report, diagnostics, month, year) -> pd.DataFrame:
    unique_phones = report.loc[report["HP_CUT"] != "", "HP_CUT"].nunique()
    periode = f"{month:02d}/{year}"
    rows = []
    for ind in INDICATORS:
        info = diagnostics["sources"][ind]
        matched = report[report[ind] == 1]
        rows.append({
            "Periode": periode,
            "Indikator": ind,
            "Sumber": info["sumber"],
            "PK": info["pk"],
            "Baris Sumber": info["baris_sumber"],
            "Nomor Unik Sumber": info["nomor_unik_sumber"],
            "Baris Sprint Match": int(len(matched)),
            "Nomor Unik Sprint Match": int(matched["HP_CUT"].nunique()),
            "% Baris Sprint Match": round(
                len(matched) / len(report) * 100, 2
            ) if len(report) else 0.0,
        })
    rows.append({
        "Periode": periode,
        "Indikator": "TOTAL",
        "Sumber": "-",
        "PK": "-",
        "Baris Sumber": "-",
        "Nomor Unik Sumber": "-",
        "Baris Sprint Match": int(report["TOTAL"].sum()),
        "Nomor Unik Sprint Match": int(unique_phones),
        "% Baris Sprint Match": "-",
    })
    return pd.DataFrame(rows)


# =========================================================
# C. LOAD
# =========================================================
EXCEL_MAX_ROWS = 1_048_575  # batas Excel (minus header)


def create_excel_report(report: pd.DataFrame, summary: pd.DataFrame) -> bytes:
    if len(report) > EXCEL_MAX_ROWS:
        raise ValueError(
            f"Baris report ({len(report):,}) melebihi batas Excel "
            f"({EXCEL_MAX_ROWS:,}). Pecah file Sprint menjadi beberapa bagian."
        )

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        report.to_excel(writer, sheet_name="Sheet1", index=False)
        summary.to_excel(writer, sheet_name="SUMMARY", index=False)

        for sheet_name, df in (("Sheet1", report), ("SUMMARY", summary)):
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for idx, col in enumerate(df.columns, start=1):
                sample = df[col].astype(str).head(200)
                width = max([len(str(col))] + [len(v) for v in sample]) + 2
                ws.column_dimensions[
                    ws.cell(row=1, column=idx).column_letter
                ].width = min(width, 40)

    return buffer.getvalue()


# =========================================================
# 1. PAGE CONFIGURATION
# =========================================================
st.set_page_config(
    page_title="Generate Sprint OTP Report",
    page_icon="📊",
    layout="wide",
)

st.title("Generate Sprint OTP Report")
st.caption("DIB - BMI")


# =========================================================
# 2. PROCESSING RULES
# =========================================================
with st.expander("Aturan proses", expanded=True):
    st.markdown(
        """
        - File Sprint dibaca hanya kolom **A–Q**.
        - PK Sprint: `recipient`.
        - PK User:
            - MDIN = `PHONE`
            - IB = `NO_HP`
            - MQRIS = `PHONE`
        - PK data pendukung lainnya:
            - MDINREG = `phone`
            - MDINREGNOPAN = `phone`
            - COB = `MOBILE_NUMBER`
            - COBMITRA = `phone`
            - HAJJ = `phone`
        - Nomor HP dinormalisasi tanpa awalan `0` atau `62`.
        - Setiap indikator bernilai **1 jika nomor ditemukan**,
          dan **0 jika nomor tidak ditemukan**.
        - `TOTAL` merupakan penjumlahan delapan indikator.
        """
    )


# =========================================================
# 3. REPORT PERIOD
# =========================================================
today = date.today()

col_month, col_year = st.columns(2)

with col_month:
    month = st.selectbox(
        "Bulan laporan",
        options=range(1, 13),
        index=today.month - 1,
        format_func=lambda value: date(2000, value, 1).strftime("%B"),
    )

with col_year:
    year = st.number_input(
        "Tahun laporan",
        min_value=2000,
        max_value=2100,
        value=today.year,
        step=1,
    )


# =========================================================
# 4. FILE UPLOADS
# =========================================================
st.header("Upload file")

sprint_file = st.file_uploader(
    "Laporan Sprint OTP (.xlsx/.xls/.csv)",
    type=["xlsx", "xls", "csv"],
)

user_file = st.file_uploader(
    "User MB PER [tanggal] — sheet MDIN, IB, MQRIS (.xlsx)",
    type=["xlsx"],
)

col_left, col_right = st.columns(2)

with col_left:
    mdinreg_file = st.file_uploader("MDINREG (.csv/.xlsx)", type=["csv", "xlsx"])
    mdinregnopan_file = st.file_uploader(
        "MDINREGNOPAN (.csv/.xlsx)", type=["csv", "xlsx"]
    )
    cob_file = st.file_uploader("COB (.csv/.xlsx)", type=["csv", "xlsx"])

with col_right:
    cobmitra_file = st.file_uploader("COBMITRA (.csv/.xlsx)", type=["csv", "xlsx"])
    hajj_file = st.file_uploader("HAJJ (.csv/.xlsx)", type=["csv", "xlsx"])


# =========================================================
# 5. GENERATE REPORT
# =========================================================
if st.button("Generate Report", type="primary", width="stretch"):

    # -----------------------------------------------------
    # 5.1 Validate uploaded files
    # -----------------------------------------------------
    uploads = [
        ("Laporan Sprint", sprint_file),
        ("Workbook User MB", user_file),
        ("MDINREG", mdinreg_file),
        ("MDINREGNOPAN", mdinregnopan_file),
        ("COB", cob_file),
        ("COBMITRA", cobmitra_file),
        ("HAJJ", hajj_file),
    ]

    missing_files = [name for name, f in uploads if f is None]

    if missing_files:
        st.error(
            "Upload file berikut terlebih dahulu: " + ", ".join(missing_files)
        )
        st.stop()

    # -----------------------------------------------------
    # 5.2 Process tracking
    # -----------------------------------------------------
    current_step = "Memulai proses ETL"

    try:
        with st.spinner("Membaca dan mencocokkan nomor HP..."):

            current_step = "Membaca file Laporan Sprint"
            sprint = read_sprint_file(sprint_file)

            current_step = "Membaca workbook User MB"
            users = read_user_workbook(user_file)

            current_step = "Membaca file MDINREG"
            mdinreg = read_source_file(mdinreg_file)

            current_step = "Membaca file MDINREGNOPAN"
            mdinregnopan = read_source_file(mdinregnopan_file)

            current_step = "Membaca file COB"
            cob = read_source_file(cob_file)

            current_step = "Membaca file COBMITRA"
            cobmitra = read_source_file(cobmitra_file)

            current_step = "Membaca file HAJJ"
            hajj = read_source_file(hajj_file)

            current_step = "Mencocokkan nomor HP"
            report, diagnostics = build_report(
                sprint, users, mdinreg, mdinregnopan, cob, cobmitra, hajj
            )

            current_step = "Membuat SUMMARY"
            summary = summarize_report(
                report, diagnostics, int(month), int(year)
            )

            current_step = "Membuat file Excel"
            excel_file = create_excel_report(report, summary)

        # -------------------------------------------------
        # 5.3 Success + metrics
        # -------------------------------------------------
        st.success("Report berhasil dibuat!")

        metric_1, metric_2, metric_3 = st.columns(3)

        with metric_1:
            st.metric("Baris Sprint", f"{len(report):,}")

        with metric_2:
            st.metric(
                "Jumlah match seluruh kategori",
                f"{int(report['TOTAL'].sum()):,}",
            )

        with metric_3:
            unique_phones = report.loc[
                report["HP_CUT"] != "", "HP_CUT"
            ].nunique()
            st.metric("Nomor HP unik Sprint", f"{unique_phones:,}")

        # -------------------------------------------------
        # 5.4 Preview
        # -------------------------------------------------
        st.subheader("Preview Sheet1")
        st.dataframe(report.head(100), width="stretch", hide_index=True)

        st.subheader("Preview SUMMARY")
        st.dataframe(summary, width="stretch", hide_index=True)

        # -------------------------------------------------
        # 5.5 Download
        # -------------------------------------------------
        file_name = f"Sprint_OTP_Report_{int(year)}_{int(month):02d}.xlsx"

        st.download_button(
            label="Download Excel Report",
            data=excel_file,
            file_name=file_name,
            mime=(
                "application/vnd.openxmlformats-officedocument"
                ".spreadsheetml.sheet"
            ),
            width="stretch",
        )

    # =====================================================
    # 6. ERROR HANDLING AND LOGGING
    # =====================================================
    except Exception as error:
        error_details = traceback.format_exc()

        st.error("Report gagal dibuat!")
        st.warning(f"Proses gagal pada tahap: {current_step}")

        st.markdown("### Pesan Error")
        st.code(str(error), language="text")

        with st.expander("Lihat Detail Error (Traceback)", expanded=True):
            st.code(error_details, language="text")

        error_log = (
            "SPRINT OTP REPORT - ERROR LOG\n"
            "====================================\n\n"
            f"Tahap Proses:\n{current_step}\n\n"
            f"Error Message:\n{str(error)}\n\n"
            f"Traceback:\n{error_details}"
        )

        st.download_button(
            label="Download Error Log",
            data=error_log,
            file_name="sprint_otp_error_log.txt",
            mime="text/plain",
            width="stretch",
        )

        st.info(
            "Periksa detail error di atas untuk mengetahui "
            "penyebab kegagalan proses. Pastikan format file, "
            "nama kolom PK, dan struktur data sudah sesuai."
        )

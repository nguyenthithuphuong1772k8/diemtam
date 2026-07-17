from __future__ import annotations

from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from mrp_core import (
    build_bom_analysis,
    filter_vendor_rows,
    lookup_code_quick,
    lookup_code_relationships,
    parse_check,
    vendor_options,
)


st.set_page_config(
    page_title="MRP V08 - Tra cứu nhanh",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
    .block-container {padding-top: .7rem; padding-bottom: 1.5rem; max-width: 1750px;}
    html, body, [class*="css"] {font-size: 13px;}
    h1 {font-size: 1.55rem !important; margin: 0 0 .2rem 0 !important; color:#173f57;}
    h2 {font-size: 1.15rem !important; margin-top: .8rem !important; color:#173f57;}
    h3 {font-size: 1rem !important; color:#173f57;}
    [data-testid="stSidebar"] {min-width: 285px; max-width: 320px;}
    [data-testid="stDataFrame"] {border:1px solid #b9c7d0; border-radius:2px;}
    [data-testid="stFileUploader"] {padding-top:0;}
    .small-note {background:#f5f8fa; border:1px solid #cbd6dc; padding:.55rem .7rem; color:#40535e;}
    .file-name {font-size:.82rem; color:#526875; margin:.25rem 0 .65rem 0;}
    .section-title {font-weight:700; color:#173f57; border-bottom:2px solid #7d9caf; padding:.25rem 0; margin:.75rem 0 .35rem 0;}
    div.stButton > button, div.stDownloadButton > button {border-radius:2px; min-height:2.2rem;}
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(show_spinner=False, max_entries=3)
def load_check(file_bytes: bytes):
    return parse_check(file_bytes)


@st.cache_data(show_spinner=False, max_entries=100)
def load_code(file_bytes: bytes, code: str):
    return lookup_code_quick(file_bytes, code)


@st.cache_data(show_spinner=False, max_entries=100)
def load_relations(file_bytes: bytes, code: str):
    return lookup_code_relationships(file_bytes, code)


@st.cache_data(show_spinner=False, max_entries=30)
def load_bom(file_bytes: bytes, rows: tuple[tuple[str, float], ...]):
    input_df = pd.DataFrame(rows, columns=["Mã thành phẩm", "Số lượng"])
    return build_bom_analysis(file_bytes, input_df)


def find_local_mrp() -> Path | None:
    folder = Path(__file__).resolve().parent
    for filename in ("MRP.xlsb", "MRP(1).xlsb"):
        candidate = folder / filename
        if candidate.exists():
            return candidate
    files = sorted(folder.glob("*.xlsb"), key=lambda item: item.stat().st_mtime, reverse=True)
    return files[0] if files else None


def number_format(value: object) -> str:
    try:
        return f"{float(value):,.0f}"
    except (TypeError, ValueError):
        return ""


def dataframe_to_excel(df: pd.DataFrame, sheet_name: str) -> bytes:
    output = BytesIO()
    with pd.ExcelWriter(output, engine="xlsxwriter", datetime_format="dd/mm/yyyy") as writer:
        safe_name = sheet_name[:31]
        df.to_excel(writer, index=False, sheet_name=safe_name)
        sheet = writer.sheets[safe_name]
        workbook = writer.book
        header = workbook.add_format(
            {"bold": True, "font_color": "#FFFFFF", "bg_color": "#315f78", "border": 1, "align": "center"}
        )
        for col, value in enumerate(df.columns):
            sheet.write(0, col, value, header)
        sheet.freeze_panes(1, 2)
        sheet.autofilter(0, 0, max(len(df), 1), max(len(df.columns) - 1, 0))
        for index, column in enumerate(df.columns):
            width = 14
            if "Mô tả" in column or column == "Customer":
                width = 34
            elif "Vendor" in column or column == "Supplier trên PO":
                width = 21
            sheet.set_column(index, index, width)
    return output.getvalue()


def status_cell(value: object) -> str:
    text = str(value)
    if text.startswith("Đỏ") or text in {"Thiếu ngay", "Quá hạn"}:
        return "background-color:#f8d7da;color:#842029;font-weight:700"
    if text.startswith("Cam") or text in {"Thiếu trong kỳ MRP", "Trong 7 ngày"}:
        return "background-color:#ffe5c2;color:#7a3e00;font-weight:600"
    if text.startswith("Vàng") or text in {"Vừa đủ", "Trong 21 ngày"}:
        return "background-color:#fff3cd;color:#664d03"
    if text in {"Đủ hàng", "Đủ", "Còn thời gian"}:
        return "background-color:#d1e7dd;color:#0f5132"
    return ""


def balance_cell(value: object) -> str:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return ""
    if number < 0:
        return "background-color:#f8d7da;color:#842029;font-weight:700"
    if number == 0:
        return "background-color:#fff3cd;color:#664d03"
    return ""


def compact_style(
    df: pd.DataFrame,
    status_columns: tuple[str, ...] = (),
    balance_columns: tuple[str, ...] = (),
):
    styler = df.style
    for column in status_columns:
        if column in df.columns:
            styler = styler.map(status_cell, subset=[column])
    usable = [column for column in balance_columns if column in df.columns]
    if usable:
        styler = styler.map(balance_cell, subset=usable)
    numeric = [column for column in df.columns if pd.api.types.is_numeric_dtype(df[column])]
    if numeric:
        styler = styler.format({column: "{:,.0f}" for column in numeric}, na_rep="")
    return styler


def weekly_excel_table(weekly: pd.DataFrame):
    if weekly.empty:
        return pd.DataFrame()
    demand = {"Dòng": "Nhu cầu"}
    balance = {"Dòng": "Số dư"}
    for _, row in weekly.iterrows():
        week = str(row["Tuần"])
        demand[week] = row["Nhu cầu"]
        balance[week] = row["Số dư"]
    return pd.DataFrame([demand, balance])


def weekly_style(df: pd.DataFrame):
    week_columns = [column for column in df.columns if column != "Dòng"]

    def style_row(row: pd.Series) -> list[str]:
        styles: list[str] = []
        is_demand = row.get("Dòng") == "Nhu cầu"
        for column in df.columns:
            if column == "Dòng":
                styles.append("background-color:#d9eaf3;font-weight:700;color:#173f57")
            elif is_demand:
                styles.append("background-color:#eef6fa;color:#254d63")
            else:
                styles.append(balance_cell(row.get(column)))
        return styles

    return df.style.apply(style_row, axis=1).format({column: "{:,.0f}" for column in week_columns}, na_rep="")


def section(title: str) -> None:
    st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)


with st.sidebar:
    st.markdown("### MRP V08 - Bản nhẹ")
    uploaded = st.file_uploader("Chọn file MRP (.xlsb)", type=["xlsb"])
    local_file = find_local_mrp()

    file_bytes: bytes | None = None
    file_name = ""
    if uploaded is not None:
        file_bytes = uploaded.getvalue()
        file_name = uploaded.name
    elif local_file is not None:
        file_bytes = local_file.read_bytes()
        file_name = local_file.name

    if file_bytes is None:
        st.info("Tải file MRP lên. Khi chạy local, có thể đặt tên file là MRP.xlsb trong cùng thư mục.")
        st.stop()

    st.markdown(f"<div class='file-name'>Đang dùng: <b>{file_name}</b></div>", unsafe_allow_html=True)
    mode = st.radio("Chức năng", ["Tra code", "Tra vendor", "Nhập BOM"], index=0)
    st.caption("Không sửa file MRP gốc. Vendor Main/Backup lấy từ CHECK cột AC/AD.")


st.title("MRP V08 - Tra cứu nhanh")
st.markdown(
    "<div class='small-note'>Giao diện dạng bảng giống Excel, không biểu đồ. Mặc định tập trung Buyer V08.</div>",
    unsafe_allow_html=True,
)


if mode == "Tra code":
    section("1. Nhập mã cần kiểm tra")
    with st.form("code_form", clear_on_submit=False):
        code_input = st.text_input("Mã vật tư / mã thành phẩm", placeholder="Ví dụ: 610041004")
        submitted = st.form_submit_button("Tra cứu", type="primary")
    if submitted:
        st.session_state["last_code"] = code_input.strip()

    code = st.session_state.get("last_code", "")
    if not code:
        st.caption("Nhập một code rồi bấm Tra cứu.")
        st.stop()

    try:
        with st.spinner("Đang đọc dữ liệu liên quan đến code..."):
            result = load_code(file_bytes, code)
    except Exception as exc:
        st.error(f"Không tra cứu được code: {exc}")
        st.stop()

    overview = result["overview"]
    daily = result["daily"]
    daily_qty = float(daily["Delivery daily / Add demand"].sum()) if not daily.empty else 0.0

    section("2. Thông tin CHECK")
    if overview.empty:
        st.warning(f"Không tìm thấy {code} trong sheet CHECK. Các bảng PO/BOM/SO bên dưới vẫn được dò nếu có dữ liệu.")
    else:
        row = overview.iloc[0]
        summary = pd.DataFrame(
            [
                {
                    "Mã vật tư": row.get("Mã vật tư", code),
                    "Mô tả": row.get("Mô tả", ""),
                    "Vendor Main (AC)": row.get("Vendor Main", ""),
                    "Vendor Backup (AD)": row.get("Vendor Backup", ""),
                    "Buyer": row.get("Buyer", ""),
                    "Tổng nhu cầu": row.get("Tổng nhu cầu", 0),
                    "Tồn kho": row.get("Tồn kho", 0),
                    "WIP": row.get("WIP", 0),
                    "PO": row.get("PO", 0),
                    "Open PO": row.get("Open PO", 0),
                    "Delivery daily": daily_qty,
                    "Tuần bắt đầu thiếu": row.get("Tuần bắt đầu thiếu", "") or "Không thiếu",
                    "Thiếu lớn nhất": row.get("Thiếu lớn nhất", 0),
                    "Trạng thái": row.get("Ưu tiên", ""),
                    "Check": row.get("Check", ""),
                }
            ]
        )
        st.dataframe(
            compact_style(summary, status_columns=("Trạng thái",)),
            hide_index=True,
            width="stretch",
            height=110,
        )

    section("3. Nhu cầu và số dư theo tuần")
    weekly_view = weekly_excel_table(result["weekly"])
    if weekly_view.empty:
        st.caption("Không có dữ liệu tuần.")
    else:
        st.dataframe(weekly_style(weekly_view), hide_index=True, width="stretch", height=115)

    section("4. PO và Delivery")
    po_df = result["po"]
    if po_df.empty:
        st.caption("Không có PO mở trong Add Demand.")
    else:
        st.dataframe(
            compact_style(po_df, status_columns=("Trạng thái",)),
            hide_index=True,
            width="stretch",
            height=min(430, 38 + len(po_df) * 35),
            column_config={
                "Ngày PO": st.column_config.DateColumn(format="DD/MM/YYYY"),
                "Delivery": st.column_config.DateColumn(format="DD/MM/YYYY"),
            },
        )

    section("5. BOM cha và SO liên quan")
    st.caption("Phần này được tách riêng để tra CHECK/PO nhanh hơn. Chỉ tải khi cần.")
    if st.button("Tải BOM cha và SO", key=f"load_relation_{code}"):
        st.session_state["relation_code"] = code
    if st.session_state.get("relation_code") == code:
        try:
            with st.spinner("Đang quét BOM và SO..."):
                relations = load_relations(file_bytes, code)
        except Exception as exc:
            st.error(f"Không đọc được BOM/SO: {exc}")
        else:
            with st.expander(f"BOM cha sử dụng code ({len(relations['parents'])} dòng)", expanded=True):
                if relations["parents"].empty:
                    st.caption("Không có mã thành phẩm nào sử dụng code này trong BOM.")
                else:
                    st.dataframe(compact_style(relations["parents"]), hide_index=True, width="stretch", height=420)

            with st.expander(f"SO liên quan ({len(relations['so'])} dòng)", expanded=False):
                if relations["so"].empty:
                    st.caption("Không có SO backlog trực tiếp hoặc qua BOM cha.")
                else:
                    st.dataframe(
                        compact_style(relations["so"]),
                        hide_index=True,
                        width="stretch",
                        height=500,
                        column_config={
                            "Create date": st.column_config.DateColumn(format="DD/MM/YYYY"),
                            "Requested date": st.column_config.DateColumn(format="DD/MM/YYYY"),
                            "Delivery date": st.column_config.DateColumn(format="DD/MM/YYYY"),
                        },
                    )


elif mode == "Tra vendor":
    try:
        with st.spinner("Đang tải sheet CHECK lần đầu..."):
            check_df, _, balance_columns = load_check(file_bytes)
    except Exception as exc:
        st.error(f"Không đọc được sheet CHECK: {exc}")
        st.stop()

    section("1. Chọn vendor và điều kiện")
    all_vendors = vendor_options(check_df)
    col1, col2, col3, col4 = st.columns([1.2, 1.2, .8, .8])
    selected_vendor = col1.selectbox("Vendor Main hoặc Backup", ["Tất cả"] + all_vendors)
    search_text = col2.text_input("Tìm code / mô tả")
    shortage_only = col3.checkbox("Chỉ mã thiếu", value=True)
    show_weeks = col4.checkbox("Hiện 21 tuần", value=False)

    result = filter_vendor_rows(
        check_df,
        vendor="" if selected_vendor == "Tất cả" else selected_vendor,
        buyer_v08_only=True,
        shortage_only=shortage_only,
        search_text=search_text,
    )

    section(f"2. Kết quả Buyer V08: {len(result):,} mã")
    base_columns = [
        "Ưu tiên", "Mã vật tư", "Mô tả", "Vendor Main", "Vendor Backup", "Buyer",
        "Tổng nhu cầu", "Tồn kho", "WIP", "PO", "Open PO",
        "Tuần bắt đầu thiếu", "Thiếu tại tuần đầu", "Thiếu lớn nhất", "Check",
    ]
    visible = [column for column in base_columns if column in result.columns]
    if show_weeks:
        visible += [column for column in balance_columns if column in result.columns]
    vendor_view = result[visible]

    if vendor_view.empty:
        st.warning("Không có dữ liệu phù hợp.")
    else:
        st.dataframe(
            compact_style(
                vendor_view,
                status_columns=("Ưu tiên",),
                balance_columns=tuple(balance_columns if show_weeks else []),
            ),
            hide_index=True,
            width="stretch",
            height=680,
        )
        st.download_button(
            "Tải kết quả Excel",
            dataframe_to_excel(vendor_view, "Vendor_V08"),
            file_name="MRP_V08_vendor.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


else:
    section("1. Nhập mã thành phẩm và số lượng")
    st.caption("Có thể copy hai cột từ Excel rồi paste vào bảng dưới.")
    default_input = pd.DataFrame(
        [{"Mã thành phẩm": "", "Số lượng": None} for _ in range(5)]
    )
    bom_input = st.data_editor(
        default_input,
        hide_index=True,
        width="stretch",
        num_rows="dynamic",
        column_config={
            "Mã thành phẩm": st.column_config.TextColumn(required=True),
            "Số lượng": st.column_config.NumberColumn(min_value=0, step=1, format="%.0f"),
        },
        key="bom_input_table",
    )
    run_bom = st.button("Kiểm tra BOM", type="primary")
    if run_bom:
        clean = bom_input.copy()
        clean["Mã thành phẩm"] = clean["Mã thành phẩm"].fillna("").astype(str).str.strip()
        clean["Số lượng"] = pd.to_numeric(clean["Số lượng"], errors="coerce").fillna(0)
        clean = clean[(clean["Mã thành phẩm"].ne("")) & (clean["Số lượng"] > 0)]
        st.session_state["bom_rows"] = tuple(
            (str(row["Mã thành phẩm"]), float(row["Số lượng"])) for _, row in clean.iterrows()
        )

    rows = st.session_state.get("bom_rows", ())
    if not rows:
        st.caption("Nhập dữ liệu rồi bấm Kiểm tra BOM.")
        st.stop()

    try:
        with st.spinner("Đang bung BOM và đối chiếu CHECK..."):
            aggregate, detail, not_found, _ = load_bom(file_bytes, rows)
    except Exception as exc:
        st.error(f"Không kiểm tra được BOM: {exc}")
        st.stop()

    if not_found:
        st.warning("Không tìm thấy trong sheet BOM: " + ", ".join(not_found))
    if aggregate.empty:
        st.warning("Không có linh kiện BOM hợp lệ.")
        st.stop()

    section("2. Kết quả linh kiện - mặc định Buyer V08")
    col1, col2, col3 = st.columns([1, 1.2, 1])
    v08_only = col1.checkbox("Chỉ Buyer V08", value=True)
    available_vendor = vendor_options(
        aggregate.rename(columns={"Vendor Main": "Vendor Main", "Vendor Backup": "Vendor Backup"})
    )
    selected_vendor = col2.selectbox("Lọc Vendor Main/Backup", ["Tất cả"] + available_vendor, key="bom_vendor")
    shortage_only = col3.checkbox("Chỉ dòng cần chú ý", value=True)

    bom_view = aggregate.copy()
    if v08_only:
        bom_view = bom_view[bom_view["Buyer"].astype(str).str.casefold().eq("v08")]
    if selected_vendor != "Tất cả":
        target = selected_vendor.casefold()
        main = bom_view["Vendor Main"].astype(str).str.casefold()
        backup = bom_view["Vendor Backup"].astype(str).str.casefold()
        bom_view = bom_view[main.eq(target) | backup.eq(target)]
    if shortage_only:
        bom_view = bom_view[bom_view["Trạng thái"].isin(["Thiếu ngay", "Thiếu trong kỳ MRP", "Vừa đủ", "Không có trong CHECK"])]

    columns = [
        "Trạng thái", "Mã linh kiện", "Mô tả", "Vendor Main", "Vendor Backup", "Buyer",
        "Nhu cầu BOM", "Tồn kho", "Stock sau BOM", "WIP", "PO", "Open PO",
        "Tuần thiếu sau BOM", "Số dư thấp nhất sau BOM", "Thiếu cần bù",
        "Số thành phẩm dùng", "Thành phẩm liên quan", "Check",
    ]
    columns = [column for column in columns if column in bom_view.columns]
    display = bom_view[columns]
    st.dataframe(
        compact_style(
            display,
            status_columns=("Trạng thái",),
            balance_columns=("Stock sau BOM", "Số dư thấp nhất sau BOM"),
        ),
        hide_index=True,
        width="stretch",
        height=650,
    )
    st.download_button(
        "Tải kết quả BOM",
        dataframe_to_excel(display, "BOM_V08"),
        file_name="MRP_V08_BOM.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    with st.expander(f"Chi tiết BOM theo từng thành phẩm ({len(detail)} dòng)", expanded=False):
        st.dataframe(compact_style(detail), hide_index=True, width="stretch", height=520)


st.caption(f"Nguồn dữ liệu: {file_name} | Bản nhẹ: bảng Excel, không biểu đồ.")

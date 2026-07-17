from __future__ import annotations

from io import BytesIO
from typing import Any, Iterable

import pandas as pd
from pyxlsb import open_workbook


EXCEL_EPOCH = pd.Timestamp("1899-12-30")


def _cell_value(cell: Any) -> Any:
    return getattr(cell, "v", cell)


def _clean_code(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0"):
        try:
            return str(int(float(text)))
        except ValueError:
            pass
    return text


def _clean_text(value: Any, blank_zero: bool = False) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        text = str(int(value))
    else:
        text = str(value).strip()
    if blank_zero and text.casefold() in {"0", "0.0", "none", "nan"}:
        return ""
    return text


def _number(value: Any) -> float:
    if value in (None, ""):
        return 0.0
    try:
        return float(value)
    except (TypeError, ValueError):
        return 0.0


def _excel_date(value: Any) -> pd.Timestamp | pd.NaT:
    if value in (None, "", 0, 0.0):
        return pd.NaT
    if isinstance(value, pd.Timestamp):
        return value.normalize()
    try:
        return (EXCEL_EPOCH + pd.to_timedelta(float(value), unit="D")).normalize()
    except (TypeError, ValueError, OverflowError):
        parsed = pd.to_datetime(value, errors="coerce", dayfirst=True)
        return parsed.normalize() if not pd.isna(parsed) else pd.NaT


def _pad(row: list[Any], length: int) -> list[Any]:
    return row + [None] * max(0, length - len(row))


def _row_values(row: Any, length: int) -> list[Any]:
    return _pad([_cell_value(cell) for cell in row], length)


def _safe_week_label(value: Any, fallback: str) -> str:
    text = _clean_text(value)
    return text if text else fallback


def _combine_vendor(main: Any, backup: Any) -> str:
    output: list[str] = []
    for value in (main, backup):
        text = _clean_text(value, blank_zero=True)
        if text and text.casefold() not in {item.casefold() for item in output}:
            output.append(text)
    return " / ".join(output)


def _derive_shortage_fields(df: pd.DataFrame, balance_columns: list[str]) -> pd.DataFrame:
    if df.empty:
        return df

    records: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        values = [_number(row.get(column)) for column in balance_columns]
        negative_indexes = [index for index, value in enumerate(values) if value < 0]
        if not negative_indexes:
            records.append(
                {
                    "Tuần bắt đầu thiếu": "",
                    "Thiếu tại tuần đầu": 0.0,
                    "Thiếu lớn nhất": 0.0,
                    "Số tuần an toàn": len(balance_columns),
                    "Ưu tiên": "Đủ hàng",
                    "Xếp hạng": 4,
                }
            )
            continue

        first_index = negative_indexes[0]
        first_value = values[first_index]
        worst_value = min(values)
        week_label = balance_columns[first_index].replace("Số dư ", "", 1)
        if first_index <= 3:
            priority, rank = "Đỏ - Thiếu ≤ 4 tuần", 1
        elif first_index <= 7:
            priority, rank = "Cam - Thiếu 5-8 tuần", 2
        else:
            priority, rank = "Vàng - Thiếu sau 8 tuần", 3
        records.append(
            {
                "Tuần bắt đầu thiếu": week_label,
                "Thiếu tại tuần đầu": abs(first_value),
                "Thiếu lớn nhất": abs(worst_value),
                "Số tuần an toàn": first_index,
                "Ưu tiên": priority,
                "Xếp hạng": rank,
            }
        )

    return pd.concat([df.reset_index(drop=True), pd.DataFrame(records)], axis=1)


def _parse_check_rows(rows: Iterable[Any], selected_codes: set[str] | None = None) -> tuple[pd.DataFrame, list[str], list[str]]:
    iterator = iter(rows)
    try:
        _ = _row_values(next(iterator), 59)
        date_header = _row_values(next(iterator), 59)
        week_header = _row_values(next(iterator), 59)
    except StopIteration:
        return pd.DataFrame(), [], []

    week_labels = [
        _safe_week_label(date_header[index], f"W{_clean_text(week_header[index]) or index - 4}")
        for index in range(33, 54)
    ]
    demand_columns = [f"Nhu cầu W{_clean_text(week_header[index]) or index + 27}" for index in range(2, 23)]
    balance_columns = [f"Số dư {label}" for label in week_labels]

    wanted = {code.casefold() for code in selected_codes or set()}
    records: list[dict[str, Any]] = []
    found: set[str] = set()
    for row in iterator:
        raw = _row_values(row, 59)
        code = _clean_code(raw[0])
        description = _clean_text(raw[1])
        if not code or not description:
            continue
        if wanted and code.casefold() not in wanted:
            continue

        record: dict[str, Any] = {
            "Mã vật tư": code,
            "Mô tả": description,
            "Tổng nhu cầu": _number(raw[23]),
            "Tồn kho": _number(raw[24]),
            "WIP": _number(raw[25]),
            "PO": _number(raw[26]),
            "Open PO": _number(raw[27]),
            # Vendor Main/Backup chỉ lấy đúng từ CHECK cột AC/AD.
            "Vendor Main": _clean_text(raw[28], blank_zero=True),
            "Vendor Backup": _clean_text(raw[29], blank_zero=True),
            "Consumption": _number(raw[30]),
            "Type": _clean_text(raw[31], blank_zero=True),
            "Miss flag": _clean_text(raw[54]),
            "TYPE flag": _clean_text(raw[55]),
            "Check": _clean_text(raw[56]),
            "Buyer": _clean_text(raw[57], blank_zero=True),
            "BOM": _clean_text(raw[58]),
        }
        for offset, column in enumerate(demand_columns, start=2):
            record[column] = _number(raw[offset])
        for offset, column in enumerate(balance_columns, start=33):
            record[column] = _number(raw[offset])
        records.append(record)
        if wanted:
            found.add(code.casefold())
            if found >= wanted:
                break

    df = pd.DataFrame.from_records(records)
    if not df.empty:
        df = _derive_shortage_fields(df, balance_columns)
        df["Vendor liên quan"] = [
            _combine_vendor(main, backup)
            for main, backup in zip(df["Vendor Main"], df["Vendor Backup"])
        ]
    return df, demand_columns, balance_columns


def parse_check(file_bytes: bytes) -> tuple[pd.DataFrame, list[str], list[str]]:
    with open_workbook(BytesIO(file_bytes)) as workbook:
        with workbook.get_sheet("CHECK") as sheet:
            return _parse_check_rows(sheet.rows())


def _parse_check_selected_workbook(
    workbook: Any,
    codes: Iterable[str],
) -> tuple[pd.DataFrame, list[str], list[str]]:
    wanted = {_clean_code(code) for code in codes if _clean_code(code)}
    if not wanted:
        return pd.DataFrame(), [], []
    with workbook.get_sheet("CHECK") as sheet:
        return _parse_check_rows(sheet.rows(), wanted)


def vendor_options(check_df: pd.DataFrame) -> list[str]:
    values: set[str] = set()
    for column in ("Vendor Main", "Vendor Backup"):
        if column not in check_df.columns:
            continue
        for value in check_df[column].fillna("").astype(str):
            text = value.strip()
            if text:
                values.add(text)
    return sorted(values, key=str.casefold)


def filter_vendor_rows(
    check_df: pd.DataFrame,
    vendor: str = "",
    buyer_v08_only: bool = True,
    shortage_only: bool = True,
    search_text: str = "",
) -> pd.DataFrame:
    result = check_df.copy()
    if buyer_v08_only and "Buyer" in result.columns:
        result = result[result["Buyer"].astype(str).str.strip().str.casefold().eq("v08")]
    if vendor:
        target = vendor.strip().casefold()
        main = result["Vendor Main"].fillna("").astype(str).str.strip().str.casefold()
        backup = result["Vendor Backup"].fillna("").astype(str).str.strip().str.casefold()
        result = result[main.eq(target) | backup.eq(target)]
    if shortage_only and "Xếp hạng" in result.columns:
        result = result[result["Xếp hạng"] < 4]
    if search_text.strip():
        keyword = search_text.strip().casefold()
        code_match = result["Mã vật tư"].astype(str).str.casefold().str.contains(keyword, regex=False)
        desc_match = result["Mô tả"].astype(str).str.casefold().str.contains(keyword, regex=False)
        result = result[code_match | desc_match]
    if result.empty:
        return result
    return result.sort_values(
        ["Xếp hạng", "Thiếu lớn nhất", "Mã vật tư"],
        ascending=[True, False, True],
    ).reset_index(drop=True)


def build_bom_analysis(
    file_bytes: bytes,
    input_df: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame, list[str], list[str]]:
    if input_df is None or input_df.empty:
        return pd.DataFrame(), pd.DataFrame(), [], []
    inputs = input_df.copy()
    if "Mã thành phẩm" not in inputs.columns or "Số lượng" not in inputs.columns:
        raise ValueError("Bảng nhập cần có cột 'Mã thành phẩm' và 'Số lượng'.")
    inputs["Mã thành phẩm"] = inputs["Mã thành phẩm"].map(_clean_code)
    inputs["Số lượng"] = pd.to_numeric(inputs["Số lượng"], errors="coerce").fillna(0.0)
    inputs = inputs[(inputs["Mã thành phẩm"].ne("")) & (inputs["Số lượng"] > 0)]
    if inputs.empty:
        return pd.DataFrame(), pd.DataFrame(), [], []
    inputs = inputs.groupby("Mã thành phẩm", as_index=False)["Số lượng"].sum()
    qty_by_parent = dict(zip(inputs["Mã thành phẩm"], inputs["Số lượng"]))
    wanted_parents = {code.casefold(): code for code in qty_by_parent}

    detail_records: list[dict[str, Any]] = []
    found_parents: set[str] = set()
    with open_workbook(BytesIO(file_bytes)) as workbook:
        with workbook.get_sheet("BOM") as sheet:
            iterator = iter(sheet.rows())
            next(iterator, None)
            for row in iterator:
                raw = _row_values(row, 7)
                parent = _clean_code(raw[0])
                if not parent or parent.casefold() not in wanted_parents:
                    continue
                component = _clean_code(raw[2])
                comp_qty = _number(raw[6])
                if not component or comp_qty == 0:
                    continue
                canonical_parent = wanted_parents[parent.casefold()]
                found_parents.add(canonical_parent)
                production_qty = float(qty_by_parent[canonical_parent])
                detail_records.append(
                    {
                        "Mã thành phẩm": canonical_parent,
                        "Mô tả thành phẩm": _clean_text(raw[1]),
                        "Số lượng": production_qty,
                        "Mã linh kiện": component,
                        "Mô tả linh kiện": _clean_text(raw[3]),
                        "Loại": _clean_text(raw[4], blank_zero=True),
                        "COMP": comp_qty,
                        "Nhu cầu BOM": production_qty * comp_qty,
                    }
                )

        detail = pd.DataFrame.from_records(detail_records)
        not_found = [code for code in qty_by_parent if code not in found_parents]
        if detail.empty:
            return pd.DataFrame(), pd.DataFrame(), not_found, []

        aggregate = (
            detail.groupby("Mã linh kiện", as_index=False)
            .agg(
                **{
                    "Mô tả linh kiện": ("Mô tả linh kiện", "first"),
                    "Loại": ("Loại", "first"),
                    "Nhu cầu BOM": ("Nhu cầu BOM", "sum"),
                    "Số thành phẩm dùng": ("Mã thành phẩm", "nunique"),
                    "Thành phẩm liên quan": ("Mã thành phẩm", lambda values: " / ".join(dict.fromkeys(map(str, values)))),
                }
            )
        )
        check_df, _, balance_columns = _parse_check_selected_workbook(workbook, aggregate["Mã linh kiện"].tolist())

    if check_df.empty:
        check_lookup = pd.DataFrame(columns=["Mã linh kiện"])
    else:
        selected = [
            "Mã vật tư", "Mô tả", "Tồn kho", "WIP", "PO", "Open PO",
            "Vendor Main", "Vendor Backup", "Buyer", "Check", *balance_columns,
        ]
        check_lookup = check_df[[column for column in selected if column in check_df.columns]].drop_duplicates("Mã vật tư")
        check_lookup = check_lookup.rename(columns={"Mã vật tư": "Mã linh kiện", "Mô tả": "Mô tả CHECK"})
    aggregate = aggregate.merge(check_lookup, on="Mã linh kiện", how="left")

    for column in ("Vendor Main", "Vendor Backup", "Buyer", "Check", "Mô tả CHECK"):
        if column not in aggregate.columns:
            aggregate[column] = ""
        aggregate[column] = aggregate[column].fillna("").astype(str).str.strip()
    for column in ("Tồn kho", "WIP", "PO", "Open PO"):
        if column not in aggregate.columns:
            aggregate[column] = 0.0
        aggregate[column] = pd.to_numeric(aggregate[column], errors="coerce").fillna(0.0)

    aggregate["Mô tả"] = aggregate["Mô tả CHECK"].where(aggregate["Mô tả CHECK"].ne(""), aggregate["Mô tả linh kiện"])
    aggregate["Stock sau BOM"] = aggregate["Tồn kho"] - aggregate["Nhu cầu BOM"]
    usable_balances = [column for column in balance_columns if column in aggregate.columns]
    if usable_balances:
        balances = aggregate[usable_balances].apply(pd.to_numeric, errors="coerce").fillna(0.0)
        adjusted = balances.sub(aggregate["Nhu cầu BOM"], axis=0)
        aggregate["Số dư thấp nhất sau BOM"] = adjusted.min(axis=1)
        first_shortage: list[str] = []
        for row_index in range(len(adjusted)):
            negatives = [column for column in usable_balances if adjusted.iloc[row_index][column] < 0]
            first_shortage.append(negatives[0].replace("Số dư ", "", 1) if negatives else "")
        aggregate["Tuần thiếu sau BOM"] = first_shortage
    else:
        aggregate["Số dư thấp nhất sau BOM"] = aggregate["Stock sau BOM"]
        aggregate["Tuần thiếu sau BOM"] = ""

    def status(row: pd.Series) -> str:
        if not str(row.get("Mô tả CHECK", "")).strip():
            return "Không có trong CHECK"
        if float(row.get("Stock sau BOM", 0)) < 0:
            return "Thiếu ngay"
        if float(row.get("Số dư thấp nhất sau BOM", 0)) < 0:
            return "Thiếu trong kỳ MRP"
        if float(row.get("Stock sau BOM", 0)) == 0:
            return "Vừa đủ"
        return "Đủ"

    aggregate["Trạng thái"] = aggregate.apply(status, axis=1)
    rank_map = {"Thiếu ngay": 1, "Thiếu trong kỳ MRP": 2, "Vừa đủ": 3, "Đủ": 4, "Không có trong CHECK": 5}
    aggregate["_rank"] = aggregate["Trạng thái"].map(rank_map).fillna(5)
    aggregate["Thiếu cần bù"] = (-aggregate["Stock sau BOM"]).clip(lower=0)
    aggregate["Vendor liên quan"] = [
        _combine_vendor(main, backup)
        for main, backup in zip(aggregate["Vendor Main"], aggregate["Vendor Backup"])
    ]
    aggregate = aggregate.sort_values(["_rank", "Thiếu cần bù", "Mã linh kiện"], ascending=[True, False, True]).drop(columns="_rank").reset_index(drop=True)
    detail = detail.sort_values(["Mã thành phẩm", "Mã linh kiện"]).reset_index(drop=True)
    return aggregate, detail, not_found, usable_balances


def lookup_code_quick(file_bytes: bytes, code: Any) -> dict[str, Any]:
    """Tra nhanh CHECK + Add Demand. Không quét BOM/SO để phản hồi nhanh."""
    material_code = _clean_code(code)
    empty = {"overview": pd.DataFrame(), "weekly": pd.DataFrame(), "po": pd.DataFrame(), "daily": pd.DataFrame()}
    if not material_code:
        return empty

    target = material_code.casefold()
    today = pd.Timestamp.today().normalize()
    with open_workbook(BytesIO(file_bytes)) as workbook:
        check_df, demand_columns, balance_columns = _parse_check_selected_workbook(workbook, [material_code])
        overview = check_df.head(1).copy()

        daily_records: list[dict[str, Any]] = []
        po_records: list[dict[str, Any]] = []
        with workbook.get_sheet("Add Demand") as sheet:
            iterator = iter(sheet.rows())
            next(iterator, None)
            for row in iterator:
                raw = _row_values(row, 19)
                daily_code = _clean_code(raw[0])
                if daily_code and daily_code.casefold() == target and _number(raw[1]) != 0:
                    daily_records.append(
                        {
                            "Mã vật tư": material_code,
                            "Delivery daily / Add demand": _number(raw[1]),
                            "Vendor ghi chú": _clean_text(raw[2], blank_zero=True),
                        }
                    )

                po_material = _clean_code(raw[12])
                remaining = _number(raw[16])
                if not po_material or po_material.casefold() != target or remaining <= 0:
                    continue
                delivery = _excel_date(raw[13])
                days = None if pd.isna(delivery) else int((delivery - today).days)
                if days is None:
                    delivery_status, delivery_rank = "Chưa có Delivery", 5
                elif days < 0:
                    delivery_status, delivery_rank = "Quá hạn", 1
                elif days <= 7:
                    delivery_status, delivery_rank = "Trong 7 ngày", 2
                elif days <= 21:
                    delivery_status, delivery_rank = "Trong 21 ngày", 3
                else:
                    delivery_status, delivery_rank = "Còn thời gian", 4
                po_records.append(
                    {
                        "PO": _clean_code(raw[9]),
                        "Item": _clean_code(raw[10]),
                        "Ngày PO": _excel_date(raw[11]),
                        "Delivery": delivery,
                        "Trạng thái": delivery_status,
                        "Số ngày còn lại": days,
                        "Order Qty": _number(raw[15]),
                        "Còn phải giao": remaining,
                        "Supplier trên PO": _clean_text(raw[17], blank_zero=True),
                        "Mô tả PO": _clean_text(raw[14]),
                        "_rank": delivery_rank,
                    }
                )

    weekly_records: list[dict[str, Any]] = []
    if not overview.empty:
        check_row = overview.iloc[0]
        for demand_column, balance_column in zip(demand_columns, balance_columns):
            weekly_records.append(
                {
                    "Tuần": balance_column.replace("Số dư ", "", 1),
                    "Nhu cầu": _number(check_row.get(demand_column)),
                    "Số dư": _number(check_row.get(balance_column)),
                }
            )

    po_df = pd.DataFrame.from_records(po_records)
    if not po_df.empty:
        po_df = po_df.sort_values(["_rank", "Delivery", "PO"], na_position="last").drop(columns="_rank").reset_index(drop=True)
    return {
        "overview": overview,
        "weekly": pd.DataFrame.from_records(weekly_records),
        "po": po_df,
        "daily": pd.DataFrame.from_records(daily_records),
    }


def lookup_code_relationships(file_bytes: bytes, code: Any) -> dict[str, pd.DataFrame]:
    """Quét BOM cha và SO liên quan. Tách riêng để màn hình tra code tải nhanh."""
    material_code = _clean_code(code)
    if not material_code:
        return {"parents": pd.DataFrame(), "so": pd.DataFrame()}
    target = material_code.casefold()

    with open_workbook(BytesIO(file_bytes)) as workbook:
        parent_records: list[dict[str, Any]] = []
        parent_keys: set[str] = set()
        with workbook.get_sheet("BOM") as sheet:
            iterator = iter(sheet.rows())
            next(iterator, None)
            for row in iterator:
                raw = _row_values(row, 7)
                component = _clean_code(raw[2])
                if not component or component.casefold() != target:
                    continue
                parent = _clean_code(raw[0])
                if not parent:
                    continue
                key = f"{parent.casefold()}|{_number(raw[6])}"
                if key in parent_keys:
                    continue
                parent_keys.add(key)
                parent_records.append(
                    {
                        "Mã thành phẩm": parent,
                        "Mô tả thành phẩm": _clean_text(raw[1]),
                        "Loại": _clean_text(raw[4], blank_zero=True),
                        "COMP": _number(raw[6]),
                    }
                )

        affected = {target}
        affected.update(record["Mã thành phẩm"].casefold() for record in parent_records)
        so_records: list[dict[str, Any]] = []
        with workbook.get_sheet("SO") as sheet:
            iterator = iter(sheet.rows())
            next(iterator, None)
            for row in iterator:
                raw = _row_values(row, 43)
                material = _clean_code(raw[11])
                if not material or material.casefold() not in affected:
                    continue
                remaining = _number(raw[28])
                if remaining <= 0:
                    continue
                sales_doc = _clean_code(raw[17])
                line_item = _clean_code(raw[18])
                so_records.append(
                    {
                        "Mã thành phẩm": material,
                        "Mô tả thành phẩm": _clean_text(raw[12]),
                        "Customer": _clean_text(raw[3], blank_zero=True),
                        "Customer PO": _clean_code(raw[15]),
                        "SO": f"{sales_doc}-{line_item}" if sales_doc and line_item else sales_doc,
                        "Create date": _excel_date(raw[20]),
                        "Requested date": _excel_date(raw[21]),
                        "Delivery date": _excel_date(raw[22]),
                        "Q'ty backlog": remaining,
                        "BL Value": _number(raw[29]),
                        "Week plan": int(_number(raw[30])) if _number(raw[30]).is_integer() else _number(raw[30]),
                    }
                )

    so_df = pd.DataFrame.from_records(so_records)
    if not so_df.empty:
        so_df = so_df.sort_values(["Week plan", "Customer", "Mã thành phẩm"], na_position="last").reset_index(drop=True)
    return {"parents": pd.DataFrame.from_records(parent_records), "so": so_df}

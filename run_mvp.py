import csv
import datetime as dt
import json
import re
import sys
import time
from pathlib import Path
from typing import Any

import pandas as pd
import win32com.client as win32

# Excel COM constants
XL_BITMAP = 2
XL_SCREEN = 1
XL_EDGE_TOP = 8
XL_EDGE_BOTTOM = 9
XL_EDGE_LEFT = 7
XL_EDGE_RIGHT = 10
XL_INSIDE_HORIZONTAL = 12
XL_INSIDE_VERTICAL = 11
XL_CONTINUOUS = 1
XL_THIN = 2
XL_AUTOMATIC = -4105
XL_NO_LINK = 1
OL_MAIL_ITEM = 0


def load_config(config_path: Path) -> dict[str, Any]:
    with config_path.open("r", encoding="utf-8") as f:
        return json.load(f)


def ordinal_day(d: dt.date) -> str:
    day = d.day
    if 11 <= (day % 100) <= 13:
        suffix = "th"
    else:
        suffix = {1: "st", 2: "nd", 3: "rd"}.get(day % 10, "th")
    return f"{day}{suffix}"


def parse_radar_date(raw_val: Any, formats: list[str]) -> tuple[dt.date, str]:
    if isinstance(raw_val, dt.datetime):
        d = raw_val.date()
    elif isinstance(raw_val, dt.date):
        d = raw_val
    else:
        s = str(raw_val).strip()
        d = None
        for fmt in formats:
            try:
                d = dt.datetime.strptime(s, fmt).date()
                break
            except ValueError:
                continue
        if d is None:
            d = dt.date.today()
    date_ordinal = f"{ordinal_day(d)} {d.strftime('%b %Y')}"
    date_display = d.strftime("%d-%b-%Y")
    return d, f"{date_ordinal}|{date_display}"


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def append_csv_log(log_path: Path, row: dict[str, Any]) -> None:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "timestamp",
        "run_id",
        "flow",
        "target",
        "status",
        "radar_load_date",
        "incomplete_total",
        "unsubmitted_total",
        "matched",
        "to_count",
        "cc_count",
        "output_file",
        "message",
    ]
    file_exists = log_path.exists()
    with log_path.open("a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        if not file_exists:
            writer.writeheader()
        writer.writerow(row)


def find_header_col(ws, header_name: str, max_rows: int = 15) -> tuple[int, int]:
    target = header_name.strip().lower()
    used = ws.UsedRange
    rows = min(used.Rows.Count, max_rows)
    cols = used.Columns.Count
    start_row = used.Row
    start_col = used.Column

    for r in range(start_row, start_row + rows):
        for c in range(start_col, start_col + cols):
            val = ws.Cells(r, c).Value
            if val is not None and str(val).strip().lower() == target:
                return r, c
    raise KeyError(f"Header '{header_name}' not found on sheet '{ws.Name}' within first {max_rows} rows.")


def sum_column_values(ws, header_name: str, max_rows: int = 15) -> float:
    header_row, col = find_header_col(ws, header_name, max_rows=max_rows)
    last_row = ws.Cells(ws.Rows.Count, col).End(-4162).Row  # xlUp = -4162
    total = 0.0
    for r in range(header_row + 1, last_row + 1):
        val = ws.Cells(r, col).Value
        if isinstance(val, (int, float)):
            total += float(val)
        elif val is not None:
            cleaned = str(val).replace(",", "").strip()
            try:
                total += float(cleaned)
            except ValueError:
                pass
    return total


def get_radar_load_date(wb, cfg: dict[str, Any]) -> str:
    sheets = cfg["excel"]["sheets"]
    ws_radar = wb.Sheets(sheets["radar_load_date"])
    radar_cell = cfg["excel"].get("radar_load_cell", "A2")
    raw_date = ws_radar.Range(radar_cell).Value
    return "" if raw_date is None else str(raw_date)


def refresh_radar_and_control(wb, excel, cfg: dict[str, Any]) -> str:
    sheets = cfg["excel"]["sheets"]
    pre_cfg = cfg.get("preprocessing", {})
    ws_radar = wb.Sheets(sheets["radar_load_date"])

    if pre_cfg.get("refresh_radar_load_date", True):
        for qt in ws_radar.QueryTables:
            qt.Refresh(BackgroundQuery=False)
        for lo in ws_radar.ListObjects:
            try:
                if lo.QueryTable is not None:
                    lo.QueryTable.Refresh(BackgroundQuery=False)
            except Exception:
                pass

    ws_control = wb.Sheets(sheets["control"])
    macro_name = pre_cfg.get("control_refresh_macro", "").strip()
    if macro_name:
        excel.Run(macro_name)
    elif pre_cfg.get("click_control_refresh_button", False):
        for shp in ws_control.Shapes:
            label = ""
            try:
                label = shp.AlternativeText or shp.TextFrame.Characters().Text
            except Exception:
                pass
            if "refresh" in label.lower():
                try:
                    excel.Run(shp.OnAction)
                    break
                except Exception:
                    pass

    if pre_cfg.get("run_workbook_refresh_all", True):
        wb.RefreshAll()

    excel.CalculateUntilAsyncQueriesDone()
    return get_radar_load_date(wb, cfg)


def reconcile_hours(wb, cfg: dict[str, Any], context_label: str) -> tuple[float, float, bool]:
    rec = cfg["reconciliation"]
    if not rec.get("enabled", True):
        return 0.0, 0.0, True

    sheets = cfg["excel"]["sheets"]
    ws_inc = wb.Sheets(sheets["incomplete_hours"])
    ws_unsub = wb.Sheets(sheets["unsubmitted"])

    inc_total = sum_column_values(
        ws_inc, rec["incomplete_hours_column"], rec.get("header_scan_rows", 15)
    )
    unsub_total = sum_column_values(
        ws_unsub, rec["unsubmitted_hours_column"], rec.get("header_scan_rows", 15)
    )
    matched = abs(inc_total - unsub_total) <= float(rec.get("tolerance", 0.01))

    if not matched and rec.get("stop_on_mismatch", True):
        raise ValueError(
            f"[{context_label}] Hours mismatch: Incomplete Hours ({rec['incomplete_hours_column']})="
            f"{inc_total:.2f} vs Unsubmitted Timecard ({rec['unsubmitted_hours_column']})={unsub_total:.2f}"
        )
    return inc_total, unsub_total, matched


def set_slicer_single_value(wb, cfg: dict[str, Any], target_value: str) -> None:
    cache_name = cfg["excel"].get("slicer_cache_name", "").strip()
    slicer_cache = None

    if cache_name:
        slicer_cache = wb.SlicerCaches(cache_name)
    else:
        for sc in wb.SlicerCaches:
            if sc.Slicers.Count > 0:
                slicer_cache = sc
                break

    if slicer_cache is None:
        raise RuntimeError("No SlicerCache found in workbook. Set excel.slicer_cache_name in config.json.")

    slicer_cache.ClearManualFilter()
    matched_any = False
    for item in slicer_cache.SlicerItems:
        should_select = str(item.Name).strip().lower() == target_value.strip().lower()
        item.Selected = should_select
        if should_select:
            matched_any = True

    if not matched_any:
        raise ValueError(f"Delivery Leader '{target_value}' not found in slicer '{slicer_cache.Name}'.")


def collect_recipients(ws_email, cfg: dict[str, Any]) -> tuple[list[str], list[str]]:
    rec_cfg = cfg["recipients"]
    used = ws_email.UsedRange
    if used.Rows.Count < 2:
        return [], []

    headers = {}
    for c in range(1, used.Columns.Count + 1):
        val = used.Cells(1, c).Value
        if val is not None:
            headers[str(val).strip().lower()] = c

    def find_col(primary: str, fallbacks: list[str]) -> int | None:
        for name in [primary, *fallbacks]:
            col = headers.get(name.strip().lower())
            if col:
                return col
        return None

    to_col = find_col(rec_cfg["email_sheet_to_column"], rec_cfg.get("fallback_to_column_names", []))
    cc_col = find_col(rec_cfg["email_sheet_cc_column"], rec_cfg.get("fallback_cc_column_names", []))

    to_set, cc_set = set(), set()
    for r in range(2, used.Rows.Count + 1):
        if to_col:
            v = used.Cells(r, to_col).Value
            if v and str(v).strip():
                to_set.add(str(v).strip())
        if cc_col:
            v = used.Cells(r, cc_col).Value
            if v and str(v).strip():
                cc_set.add(str(v).strip())

    return sorted(to_set), sorted(cc_set)


def apply_borders(ws) -> None:
    rng = ws.UsedRange
    if rng.Rows.Count == 0 or rng.Columns.Count == 0:
        return
    for edge in (
        XL_EDGE_LEFT,
        XL_EDGE_TOP,
        XL_EDGE_BOTTOM,
        XL_EDGE_RIGHT,
        XL_INSIDE_VERTICAL,
        XL_INSIDE_HORIZONTAL,
    ):
        try:
            border = rng.Borders(edge)
            border.LineStyle = XL_CONTINUOUS
            border.Weight = XL_THIN
            border.ColorIndex = XL_AUTOMATIC
        except Exception:
            pass


def break_all_links(wb) -> None:
    try:
        links = wb.LinkSources(XL_NO_LINK)
        if links:
            for link in links:
                wb.BreakLink(Name=link, Type=XL_NO_LINK)
    except Exception:
        pass


def get_bitmap_range(ws, override: str):
    if override.strip():
        return ws.Range(override.strip())
    return ws.UsedRange


def create_outlook_draft_with_bitmap(
    excel_range,
    to_list: list[str],
    cc_list: list[str],
    subject: str,
    attachment_path: Path | None,
    cfg: dict[str, Any],
) -> None:
    appearance = cfg["excel"].get("copy_picture_appearance", XL_SCREEN)
    pic_format = cfg["excel"].get("copy_picture_format", XL_BITMAP)
    excel_range.CopyPicture(Appearance=appearance, Format=pic_format)
    time.sleep(0.3)

    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(OL_MAIL_ITEM)
    mail.To = "; ".join(to_list)
    mail.CC = "; ".join(cc_list)
    mail.Subject = subject
    if attachment_path and cfg["outlook"].get("attach_exported_workbook", True):
        mail.Attachments.Add(str(attachment_path))

    mail.Display()
    time.sleep(float(cfg["outlook"].get("paste_delay_seconds", 0.4)))
    doc = mail.GetInspector.WordEditor
    doc.Range(0, 0).Paste()
    mail.Save()

    if not cfg["outlook"].get("create_draft_only", True):
        mail.Send()


def enrich_variants_with_pandas(cfg: dict[str, Any]) -> None:
    hc_path = cfg["paths"].get("headcount_report", "").strip()
    sg_path = cfg["paths"].get("seven_g_report", "").strip()
    if hc_path and Path(hc_path).exists():
        _ = pd.read_excel(hc_path) if hc_path.endswith((".xlsx", ".xlsm")) else pd.read_csv(hc_path)
    if sg_path and Path(sg_path).exists():
        _ = pd.read_excel(sg_path) if sg_path.endswith((".xlsx", ".xlsm")) else pd.read_csv(sg_path)


def write_automation_log_sheet(wb, sheet_name: str, row_values: list[Any]) -> None:
    try:
        ws = wb.Sheets(sheet_name)
    except Exception:
        return
    next_row = ws.Cells(ws.Rows.Count, 1).End(-4162).Row + 1
    for idx, val in enumerate(row_values, start=1):
        ws.Cells(next_row, idx).Value = val


def main() -> int:
    cfg_path = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("config.json")
    cfg = load_config(cfg_path)

    run_id = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    log_path = Path(cfg["paths"]["log_csv"])
    out_dir = Path(cfg["paths"]["output_dir"])
    template_path = Path(cfg["paths"]["template_xlsm"])
    sheets = cfg["excel"]["sheets"]
    pre_cfg = cfg.get("preprocessing", {})
    preprocessing_enabled = bool(pre_cfg.get("enabled", True))

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = bool(cfg["excel"].get("visible", False))
    excel.DisplayAlerts = bool(cfg["excel"].get("display_alerts", False))

    wb = None
    try:
        wb = excel.Workbooks.Open(str(template_path))

        if preprocessing_enabled:
            raw_radar_date = refresh_radar_and_control(wb, excel, cfg)
            pre_label = "Initial Refresh"
            pre_msg = "Initial refresh & reconciliation passed"
        else:
            excel.CalculateUntilAsyncQueriesDone()
            raw_radar_date = get_radar_load_date(wb, cfg)
            pre_label = "Skipped Refresh (Unsubmitted Hours Verification)"
            pre_msg = "Preprocessing disabled; started directly from unsubmitted hours verification"

        radar_date, date_bundle = parse_radar_date(
            raw_radar_date, cfg["naming"].get("date_formats_to_try", ["%d-%m-%Y"])
        )
        date_ordinal, date_display = date_bundle.split("|", 1)

        if preprocessing_enabled or pre_cfg.get("verify_unsubmitted_hours_on_skip", True):
            inc_init, unsub_init, matched_init = reconcile_hours(wb, cfg, pre_label)
        else:
            inc_init, unsub_init, matched_init = 0.0, 0.0, True

        append_csv_log(
            log_path,
            {
                "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
                "run_id": run_id,
                "flow": "PRECHECK",
                "target": "ALL",
                "status": "OK" if matched_init else "MISMATCH",
                "radar_load_date": raw_radar_date,
                "incomplete_total": inc_init,
                "unsubmitted_total": unsub_init,
                "matched": matched_init,
                "to_count": 0,
                "cc_count": 0,
                "output_file": "",
                "message": pre_msg,
            },
        )

        # Flow A: Delivery Leaders (tier_3)
        tier3_cfg = cfg["flows"].get("tier_3", {})
        if tier3_cfg.get("enabled", True):
            for dl_entry in tier3_cfg.get("delivery_leaders", []):
                dl_name = dl_entry["name"] if isinstance(dl_entry, dict) else str(dl_entry)
                segment = (
                    dl_entry.get("segment", tier3_cfg.get("segment_default", "CTP Services"))
                    if isinstance(dl_entry, dict)
                    else tier3_cfg.get("segment_default", "CTP Services")
                )
                pattern = (
                    dl_entry.get("filename_pattern", cfg["naming"]["filename_pattern"])
                    if isinstance(dl_entry, dict)
                    else cfg["naming"]["filename_pattern"]
                )

                set_slicer_single_value(wb, cfg, dl_name)
                excel.CalculateUntilAsyncQueriesDone()

                inc_tot, unsub_tot, matched = reconcile_hours(wb, cfg, f"DL:{dl_name}")
                to_list, cc_list = collect_recipients(wb.Sheets(sheets["email_id"]), cfg)

                filename = sanitize_filename(
                    pattern.format(
                        date_ordinal=date_ordinal,
                        date_iso=radar_date.isoformat(),
                        segment=segment,
                        dl=dl_name,
                    )
                )
                out_file = out_dir / filename
                out_dir.mkdir(parents=True, exist_ok=True)

                wb.SaveCopyAs(str(out_file))
                exp_wb = excel.Workbooks.Open(str(out_file))
                try:
                    if cfg["excel"].get("apply_borders_to_incomplete", True):
                        apply_borders(exp_wb.Sheets(sheets["incomplete_hours"]))
                    for hide_name in cfg["excel"].get("sheets_to_hide_on_export", []):
                        for ws in exp_wb.Sheets:
                            if ws.Name == hide_name:
                                ws.Visible = 2
                    exp_wb.Save()

                    subject = cfg["naming"]["subject_pattern"].format(
                        segment=f"{dl_name} ({segment})",
                        date_display=date_display,
                    )
                    ws_inc_exp = exp_wb.Sheets(sheets["incomplete_hours"])
                    bmp_rng = get_bitmap_range(
                        ws_inc_exp, cfg["excel"].get("bitmap_range_override", "")
                    )
                    create_outlook_draft_with_bitmap(
                        bmp_rng, to_list, cc_list, subject, out_file, cfg
                    )
                finally:
                    exp_wb.Close(SaveChanges=False)

                if cfg["outlook"].get("write_automation_log_sheet", True):
                    write_automation_log_sheet(
                        wb,
                        sheets["automation_log"],
                        [
                            run_id,
                            dt.datetime.now().isoformat(timespec="seconds"),
                            "tier_3",
                            dl_name,
                            inc_tot,
                            unsub_tot,
                            str(out_file),
                        ],
                    )

                append_csv_log(
                    log_path,
                    {
                        "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
                        "run_id": run_id,
                        "flow": "tier_3",
                        "target": dl_name,
                        "status": "DRAFT_CREATED",
                        "radar_load_date": raw_radar_date,
                        "incomplete_total": inc_tot,
                        "unsubmitted_total": unsub_tot,
                        "matched": matched,
                        "to_count": len(to_list),
                        "cc_count": len(cc_list),
                        "output_file": str(out_file),
                        "message": "Exported and drafted",
                    },
                )

        # Flows B & C: Variants (DOS, ETMF, Multi_DL_Unmapped)
        enabled_variants = [v for v in cfg["flows"].get("variants", []) if v.get("enabled", False)]
        if enabled_variants:
            enrich_variants_with_pandas(cfg)
            for v in enabled_variants:
                v_name = v["name"]
                segment = v.get("segment", v_name)
                filename = sanitize_filename(
                    cfg["naming"]["filename_pattern"].format(
                        date_ordinal=date_ordinal,
                        date_iso=radar_date.isoformat(),
                        segment=segment,
                        dl=v_name,
                    )
                )
                out_file = out_dir / filename
                append_csv_log(
                    log_path,
                    {
                        "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
                        "run_id": run_id,
                        "flow": "variant",
                        "target": v_name,
                        "status": "SKIPPED_HOOK",
                        "radar_load_date": raw_radar_date,
                        "incomplete_total": "",
                        "unsubmitted_total": "",
                        "matched": "",
                        "to_count": 0,
                        "cc_count": 0,
                        "output_file": str(out_file),
                        "message": "Variant enrichment hook ready for headcount/7G report mapping",
                    },
                )

        return 0
    except Exception as exc:
        append_csv_log(
            log_path,
            {
                "timestamp": dt.datetime.now().isoformat(timespec="seconds"),
                "run_id": run_id,
                "flow": "ERROR",
                "target": "RUN",
                "status": "FAILED",
                "radar_load_date": "",
                "incomplete_total": "",
                "unsubmitted_total": "",
                "matched": False,
                "to_count": 0,
                "cc_count": 0,
                "output_file": "",
                "message": str(exc),
            },
        )
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        try:
            excel.Quit()
        except Exception:
            pass


if __name__ == "__main__":
    raise SystemExit(main())

### PAYROLL V1

import argparse
import re
import sys
from datetime import datetime, time
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit(
        "Missing dependency: openpyxl\n"
        "Install it with:\n"
        "python -m pip install openpyxl"
    ) from exc



DEFAULT_START_DATE = "2026-06-26"
DEFAULT_END_DATE = "2026-07-15"

WEEKDAYS = [
    "MONDAY",
    "TUESDAY",
    "WEDNESDAY",
    "THURSDAY",
    "FRIDAY",
]

ALL_WEEKDAYS = WEEKDAYS + [
    "SATURDAY",
    "SUNDAY",
]

DTR_TS_FORMAT = "%d %b %Y %I:%M:%S %p"



def parse_dtr_timestamp(value):
    """
    Parse timestamps used by the DTR/Biometrics files.
    """

    if value is None:
        return None

    if isinstance(value, datetime):
        return value

    # Excel date/time objects
    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        if hasattr(value, "hour"):
            try:
                return datetime(
                    value.year,
                    value.month,
                    value.day,
                    value.hour,
                    value.minute,
                    value.second,
                )
            except Exception:
                pass

    text = str(value).strip()

    if not text:
        return None

    formats = (
        DTR_TS_FORMAT,
        "%d %b %Y %I:%M %p",
        "%d %b %Y %H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
        "%Y-%m-%d %I:%M:%S %p",
        "%d-%b-%Y %H:%M:%S",
        "%m/%d/%Y %H:%M:%S",
        "%d/%m/%Y %H:%M:%S",
        "%m/%d/%Y %I:%M:%S %p",
        "%d/%m/%Y %I:%M:%S %p",
    )

    for fmt in formats:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            pass

    return None


def parse_user_time(text):
    """
    Accepts:
        8:00 AM
        08:00 AM
        8 AM
        17:00
        5:00 PM
        5 PM
    """

    if text is None:
        return None

    text = str(text).strip()

    if not text:
        return None

    formats = (
        "%I:%M %p",
        "%I %p",
        "%H:%M",
        "%H",
    )

    for fmt in formats:
        try:
            return datetime.strptime(
                text.upper(),
                fmt
            ).time()
        except ValueError:
            pass

    return None


def parse_date_value(value):
    """
    Parse explicit YYYY-MM-DD style values.
    """

    if value is None:
        return None

    if isinstance(value, datetime):
        return value.date()

    if hasattr(value, "year") and hasattr(value, "month") and hasattr(value, "day"):
        try:
            return value.date()
        except Exception:
            pass

    text = str(value).strip()

    if not text:
        return None

    formats = (
        "%Y-%m-%d",
        "%Y/%m/%d",
        "%d-%m-%Y",
        "%d/%m/%Y",
    )

    for fmt in formats:
        try:
            return datetime.strptime(
                text,
                fmt
            ).date()
        except ValueError:
            pass

    return None

def parse_date_label(text, default_year=2026):
    """
    Handles dates such as:

        June 29 2026
        June 29, 2026
        Jun 29 2026
        Jun 29
        29 Jun 2026
        29 Jun
    """

    if text is None:
        return None

    if isinstance(text, datetime):
        return text.date()

    if hasattr(text, "year") and hasattr(text, "month") and hasattr(text, "day"):
        try:
            return text.date()
        except Exception:
            pass

    s = str(text).strip()

    if not s:
        return None

    # Remove weekday suffix.
    s = re.sub(
        r"\s*,?\s*"
        r"(MON|TUE|WED|THU|FRI|SAT|SUN|"
        r"MONDAY|TUESDAY|WEDNESDAY|THURSDAY|FRIDAY|SATURDAY|SUNDAY)"
        r"\s*$",
        "",
        s,
        flags=re.IGNORECASE,
    ).strip()

    # Remove ordinal suffixes:
    # June 29th -> June 29
    # June 1st -> June 1
    s = re.sub(
        r"(\d{1,2})(st|nd|rd|th)\b",
        r"\1",
        s,
        flags=re.IGNORECASE,
    )

    formats_with_year = (
        "%B %d %Y",
        "%b %d %Y",
        "%d %B %Y",
        "%d %b %Y",
        "%Y %B %d",
        "%Y %b %d",
        "%B %d, %Y",
        "%b %d, %Y",
        "%d %B, %Y",
        "%d %b, %Y",
    )

    formats_without_year = (
        "%B %d",
        "%b %d",
        "%d %B",
        "%d %b",
    )

   
    for fmt in formats_with_year:
        try:
            return datetime.strptime(
                s,
                fmt
            ).date()
        except ValueError:
            pass


    for fmt in formats_without_year:
        try:
            parsed = datetime.strptime(
                s,
                fmt
            )

            return parsed.replace(
                year=default_year
            ).date()

        except ValueError:
            pass

    return None



def get_actual_weekday(date_value):
    """
    NEVER trust the DTR's weekday column.

    Python calculates the weekday directly from the date.
    """

    if date_value is None:
        return ""

    return date_value.strftime("%A").upper()




def find_header_column(ws, possible_names):
    """
    Searches the first 10 rows for a header such as:

        Remarks
        Remark
        Payroll Remarks
    """

    wanted = {
        str(x).strip().upper()
        for x in possible_names
    }

    for r in range(
        1,
        min(ws.max_row, 10) + 1
    ):

        for c in range(
            1,
            ws.max_column + 1
        ):

            value = ws.cell(
                row=r,
                column=c
            ).value

            if value is None:
                continue

            text = str(value).strip().upper()

            if text in wanted:
                return c

    return None



def extract_dtr_timestamps(ws, row):
    """
    Looks through the row for datetime values.

    This is intentionally broad because DTR layouts can differ.
    """

    found = []

    for c in range(
        3,
        ws.max_column + 1
    ):

        value = ws.cell(
            row=row,
            column=c
        ).value

        dt = parse_dtr_timestamp(value)

        if dt is not None:
            found.append(dt)

    return found



class DTRDay:

    def __init__(
        self,
        date_label,
        date_value,
        dtr_weekday,
        actual_weekday,
        status,
        dtr_in,
        dtr_out,
        payroll_remarks,
    ):

        self.date_label = date_label
        self.date_value = date_value

        # Kept for comparison/debugging only.
        self.dtr_weekday = dtr_weekday

        # THIS is the weekday actually used.
        self.actual_weekday = actual_weekday

        self.status = status
        self.dtr_in = dtr_in
        self.dtr_out = dtr_out
        self.payroll_remarks = payroll_remarks




def load_dtr(path, default_year=2026):

    wb = openpyxl.load_workbook(
        path,
        data_only=True
    )

    ws = wb.active


    employee_id = None

    for r in range(
        1,
        ws.max_row + 1
    ):

        value = ws.cell(
            row=r,
            column=2
        ).value

        if isinstance(value, (int, float)):

            employee_id = int(value)
            break

        if isinstance(value, str):

            text = value.strip()

            if text.isdigit():

                employee_id = int(text)
                break

    

    remarks_col = find_header_column(
        ws,
        [
            "REMARKS",
            "REMARK",
            "PAYROLL REMARKS",
            "PAYROLL REMARK",
        ]
    )

    if remarks_col is None:

        print(
            "\nWARNING:"
        )

        print(
            "Could not find the DTR Remarks column."
        )

        print(
            "Payroll LATE / U.T. / ABSENT checks "
            "cannot be performed correctly."
        )


    days = []

    for r in range(
        1,
        ws.max_row + 1
    ):

        date_label = ws.cell(
            row=r,
            column=3
        ).value

        dtr_weekday = ws.cell(
            row=r,
            column=4
        ).value

        column_e = ws.cell(
            row=r,
            column=5
        ).value

        date_value = parse_date_label(
            date_label,
            default_year=default_year
        )

        if date_value is None:
            continue

        actual_weekday = get_actual_weekday(
            date_value
        )



        payroll_remarks = ""

        if remarks_col is not None:

            value = ws.cell(
                row=r,
                column=remarks_col
            ).value

            if value is not None:

                payroll_remarks = str(
                    value
                ).strip()


        status = "WORK"


        dtr_in = None
        dtr_out = None

        row_timestamps = extract_dtr_timestamps(
            ws,
            r
        )

        if row_timestamps:

            dtr_in = row_timestamps[0]

            next_row_timestamps = extract_dtr_timestamps(
                ws,
                r + 1
            )

            if next_row_timestamps:
                dtr_out = next_row_timestamps[0]



        if (
            isinstance(column_e, str)
            and column_e.strip().upper() == "NO WORK"
        ):

            status = "NO WORK"

        elif (
            column_e is not None
            and str(column_e).strip() != ""
            and dtr_in is None
        ):

            status = str(
                column_e
            ).strip()



        if dtr_in is None:

            ts_in = parse_dtr_timestamp(
                column_e
            )

            if ts_in is not None:

                dtr_in = ts_in

                next_e = ws.cell(
                    row=r + 1,
                    column=5
                ).value

                ts_out = parse_dtr_timestamp(
                    next_e
                )

                if ts_out is not None:
                    dtr_out = ts_out



        if re.search(
            r"\bABSENT\b",
            payroll_remarks.upper()
        ):

            status = "ABSENT"

        days.append(
            DTRDay(
                date_label=str(
                    date_label
                ).strip(),

                date_value=date_value,

                dtr_weekday=str(
                    dtr_weekday
                ).strip()
                if dtr_weekday is not None
                else "",

                actual_weekday=actual_weekday,

                status=status,

                dtr_in=dtr_in,
                dtr_out=dtr_out,

                payroll_remarks=payroll_remarks,
            )
        )

    return employee_id, days




def load_biometrics(
    path,
    employee_id=None
):

    wb = openpyxl.load_workbook(
        path,
        data_only=True
    )

    ws = wb.active

    by_date = {}

    for r in range(
        1,
        ws.max_row + 1
    ):



        if employee_id is not None:

            emp_raw = ws.cell(
                row=r,
                column=2
            ).value

            try:

                emp_value = int(
                    float(
                        str(
                            emp_raw
                        ).strip()
                    )
                ) if emp_raw is not None else None

            except (
                TypeError,
                ValueError
            ):

                emp_value = None

            if emp_value != employee_id:
                continue


        timestamp_raw = ws.cell(
            row=r,
            column=3
        ).value

        tap_type_raw = ws.cell(
            row=r,
            column=4
        ).value

        timestamp = parse_dtr_timestamp(
            timestamp_raw
        )

        if timestamp is None:
            continue

        if tap_type_raw is None:
            continue

        tap_type = str(
            tap_type_raw
        ).strip().upper()

        date_value = timestamp.date()

        entry = by_date.setdefault(
            date_value,
            {
                "in": None,
                "out": None,
                "taps": 0,
            }
        )

        entry["taps"] += 1



        if tap_type == "C/IN":

            if (
                entry["in"] is None
                or timestamp < entry["in"]
            ):

                entry["in"] = timestamp



        elif tap_type == "C/OUT":

            if (
                entry["out"] is None
                or timestamp > entry["out"]
            ):

                entry["out"] = timestamp

    return by_date



def ask_weekday_schedule():
    """
    Automatically use 8:00 AM to 5:00 PM for every employee,
    Monday through Friday. No schedule input is required.
    """
    schedule = {}

    for weekday in WEEKDAYS:
        schedule[weekday] = {
            "start": time(8, 0),
            "end": time(17, 0),
            "type": "FULL DAY",
        }

    print()
    print("=" * 60)
    print("EMPLOYEE SCHEDULE")
    print("=" * 60)
    print("Automatic schedule: 8:00 AM - 5:00 PM")
    print("Applied to all weekdays (Monday-Friday).")
    print()

    return schedule


def payroll_marked_late(remarks):

    text = str(
        remarks or ""
    ).upper()

    return bool(
        re.search(
            r"\bLATE\b",
            text
        )
    )


def payroll_marked_ut(remarks):

    text = str(
        remarks or ""
    ).upper()

    return bool(
        re.search(
            r"""
            \bU\.?\s*T\.?\b
            |
            \bUNDERTIME\b
            |
            \bUNDER\s+TIME\b
            """,
            text,
            flags=re.IGNORECASE | re.VERBOSE
        )
    )


def payroll_marked_absent(remarks):

    text = str(
        remarks or ""
    ).upper()

    return bool(
        re.search(
            r"\bABSENT\b",
            text
        )
    )


# ============================================================
# TIME COMPARISON
# ============================================================

def minutes_late(
    actual,
    expected
):

    if actual is None or expected is None:
        return 0

    actual_dt = datetime.combine(
        actual.date(),
        actual.time()
    )

    expected_dt = datetime.combine(
        actual.date(),
        expected
    )

    difference = (
        actual_dt - expected_dt
    ).total_seconds() / 60

    return max(
        0,
        int(difference)
    )


def minutes_undertime(
    actual,
    expected
):

    if actual is None or expected is None:
        return 0

    actual_dt = datetime.combine(
        actual.date(),
        actual.time()
    )

    expected_dt = datetime.combine(
        actual.date(),
        expected
    )

    difference = (
        expected_dt - actual_dt
    ).total_seconds() / 60

    return max(
        0,
        int(difference)
    )


# ============================================================
# BUILD REMARKS
# ============================================================

def build_remarks(
    dtr_day,
    bio_entry,
    daily_schedule
):

     # ========================================================
    # WORK FROM HOME
    # ========================================================
    # Any DTR status/remark containing "WORK FROM HOME"
    # is completely skipped and is NOT considered an issue.

    wfh_text = " ".join([
        str(dtr_day.status or ""),
        str(dtr_day.payroll_remarks or ""),
    ]).upper()

    if "WORK FROM HOME" in wfh_text:
        return "WORK FROM HOME - SKIPPED", False

    issues = []


    payroll_remarks = (
        dtr_day.payroll_remarks
        or ""
    )

    marked_late = payroll_marked_late(
        payroll_remarks
    )

    marked_ut = payroll_marked_ut(
        payroll_remarks
    )

    marked_absent = payroll_marked_absent(
        payroll_remarks
    )

    schedule_start = (
        daily_schedule["start"]
        if daily_schedule
        else None
    )

    schedule_end = (
        daily_schedule["end"]
        if daily_schedule
        else None
    )

    schedule_type = (
        daily_schedule["type"]
        if daily_schedule
        else "NO CLASS"
    )

    # ========================================================
    # ACTUAL BIOMETRICS
    # ========================================================

    bio_in = (
        bio_entry.get("in")
        if bio_entry
        else None
    )

    bio_out = (
        bio_entry.get("out")
        if bio_entry
        else None
    )

    # ========================================================
    # NO CLASS / NO SCHEDULE
    # ========================================================

    if schedule_start is None or schedule_end is None:

        if marked_late:

            issues.append(
                "No class/work schedule but marked LATE."
            )

        if marked_ut:

            issues.append(
                "No class/work schedule but marked U.T."
            )

        if bio_in or bio_out:

            issues.append(
                "No class/work schedule but "
                "biometrics has attendance."
            )

        if not issues:

            return "OK - No scheduled work", False

        return (
            " | ".join(issues),
            True
        )

    # ========================================================
    # NO WORK
    # ========================================================

    if dtr_day.status.upper() == "NO WORK":

        if bio_entry and bio_entry.get("taps", 0) > 0:

            issues.append(
                "DTR says NO WORK but biometrics "
                "has attendance."
            )

        return (
            " | ".join(issues)
            if issues
            else "OK - NO WORK",
            bool(issues)
        )

    # ========================================================
    # ABSENT
    # ========================================================

    if marked_absent:

        if bio_in or bio_out:

            issues.append(
                "Payroll marked ABSENT but "
                "biometrics has attendance."
            )

        elif dtr_day.dtr_in or dtr_day.dtr_out:

            issues.append(
                "Payroll marked ABSENT but DTR "
                "contains attendance."
            )

        return (
            " | ".join(issues)
            if issues
            else "OK - Payroll marked ABSENT",
            bool(issues)
        )

    # ========================================================
    # DTR VS BIOMETRICS C/IN
    # ========================================================

    if dtr_day.dtr_in is None:

        if bio_in is not None:

            issues.append(
                "DTR C/In missing but Biometrics "
                "has C/In."
            )

    elif bio_in is None:

        issues.append(
            "No C/In (Biometrics)."
        )

    else:

        dtr_in_normalized = (
            dtr_day.dtr_in.replace(
                second=0,
                microsecond=0
            )
        )

        bio_in_normalized = (
            bio_in.replace(
                second=0,
                microsecond=0
            )
        )

        if dtr_in_normalized != bio_in_normalized:

            issues.append(
                "C/In MISMATCH "
                f"(DTR {dtr_day.dtr_in.strftime('%I:%M:%S %p')} "
                f"vs Biometrics {bio_in.strftime('%I:%M:%S %p')})."
            )

    # ========================================================
    # DTR VS BIOMETRICS C/OUT
    # ========================================================

    if dtr_day.dtr_out is None:

        if bio_out is not None:

            issues.append(
                "DTR C/Out missing but Biometrics "
                "has C/Out."
            )

    elif bio_out is None:

        issues.append(
            "No C/Out (Biometrics)."
        )

    else:

        dtr_out_normalized = (
            dtr_day.dtr_out.replace(
                second=0,
                microsecond=0
            )
        )

        bio_out_normalized = (
            bio_out.replace(
                second=0,
                microsecond=0
            )
        )

        if dtr_out_normalized != bio_out_normalized:

            issues.append(
                "C/Out MISMATCH "
                f"(DTR {dtr_day.dtr_out.strftime('%I:%M:%S %p')} "
                f"vs Biometrics {bio_out.strftime('%I:%M:%S %p')})."
            )



    late_minutes = minutes_late(
        actual_in,
        schedule_start
    )

    actual_late = (
        late_minutes > 0
    )

    # ========================================================
    # UNDERTIME CALCULATION
    # ========================================================

    undertime_minutes = minutes_undertime(
        actual_out,
        schedule_end
    )

    actual_undertime = (
        undertime_minutes > 0
    )


    if actual_late:

        issues.append(
            f"LATE: {late_minutes} min late "
            f"(expected {schedule_start.strftime('%I:%M %p')}, "
            f"actual {actual_in.strftime('%I:%M %p')})."
        )

        if not marked_late:

            issues.append(
                "Late but not marked."
            )

    elif marked_late:

        # Employee was NOT actually late.
        if schedule_type == "AFTERNOON":

            issues.append(
                "No morning class but marked LATE."
            )

        else:

            issues.append(
                "Payroll marked LATE but actual "
                "attendance is not late."
            )



    if actual_undertime:

        issues.append(
            f"UNDERTIME: {undertime_minutes} min early "
            f"(expected {schedule_end.strftime('%I:%M %p')}, "
            f"actual {actual_out.strftime('%I:%M %p')})."
        )

        if not marked_ut:

            issues.append(
                "Not marked as U.T."
            )

    elif marked_ut:

        if schedule_type == "MORNING":

            issues.append(
                "No afternoon class but marked U.T."
            )

        else:

            issues.append(
                "Payroll marked U.T. but actual "
                "attendance is not undertime."
            )



    if bio_entry is None:

        issues.append(
            "No biometrics record for this date."
        )

    else:

        if bio_in is None:

            issues.append(
                "No C/In (Biometrics)."
            )

        if bio_out is None:

            issues.append(
                "No C/Out (Biometrics)."
            )


    if not issues:

        return "OK", False

    return (
        " | ".join(issues),
        True
    )


HEADER_FILL = PatternFill(
    start_color="1F4E78",
    end_color="1F4E78",
    fill_type="solid"
)

HEADER_FONT = Font(
    name="Arial",
    bold=True,
    color="FFFFFF"
)

ISSUE_FILL = PatternFill(
    start_color="FCE4E4",
    end_color="FCE4E4",
    fill_type="solid"
)

OK_FILL = PatternFill(
    start_color="E2F0D9",
    end_color="E2F0D9",
    fill_type="solid"
)

BASE_FONT = Font(
    name="Arial"
)


def write_output(path, rows):

    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "Issues"

    headers = [
        "Date",
        "DTR Day",
        "Issues / Remarks",
    ]

    ws.append(headers)

    # Header formatting
    for c in range(1, len(headers) + 1):

        cell = ws.cell(
            row=1,
            column=c
        )

        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True
        )

    row_number = 2

    # ONLY write flagged rows
    for row in rows:

        if not row["has_issue"]:
            continue

        ws.cell(
            row=row_number,
            column=1,
            value=row["date_label"]
        )

        ws.cell(
            row=row_number,
            column=2,
            value=row["actual_weekday"]
        )

        ws.cell(
            row=row_number,
            column=3,
            value=row["remarks"]
        )

        for c in range(1, 4):

            cell = ws.cell(
                row=row_number,
                column=c
            )

            cell.font = BASE_FONT
            cell.fill = ISSUE_FILL

            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )

        row_number += 1

    # Column widths
    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 100

    ws.freeze_panes = "A2"

    wb.save(path)



def fmt_dt(dt):

    if dt is None:
        return ""

    return dt.strftime(
        "%Y-%m-%d %I:%M:%S %p"
    )


def fmt_time(t):

    if t is None:
        return ""

    return t.strftime(
        "%I:%M %p"
    )



def filter_dtr_days(
    days,
    start_date,
    end_date
):

    result = []

    for day in days:

        if day.date_value is None:
            continue

        if (
            start_date
            <= day.date_value
            <= end_date
        ):

            result.append(day)

    return result



def main():
    parser = argparse.ArgumentParser(
        description="PAYROLL CHECKER"
    )

    parser.add_argument(
        "--dtr",
        help="Path to DTR .xlsx"
    )

    parser.add_argument(
        "--biometrics",
        help="Path to Biometrics .xlsx"
    )

    parser.add_argument(
        "--output",
        help="Output .xlsx path"
    )

    parser.add_argument(
        "--start-date",
        help="Start date YYYY-MM-DD"
    )

    parser.add_argument(
        "--end-date",
        help="End date YYYY-MM-DD"
    )

    args = parser.parse_args()

    # Command-line file arguments are kept for compatibility.
    # Interactive mode is the normal workflow.
    while True:
        print()
        print("=" * 60)
        print("PAYROLL CHECKER")
        print("=" * 60)
        print()

        # ========================================================
        # 1. SURNAME
        # ========================================================
        while True:
            employee_surname = input(
                "Enter employee surname: "
            ).strip()

            if employee_surname:
                break

            print("ERROR: Surname cannot be blank.")
            print()

        # ========================================================
        # 2. USER TYPE
        # ========================================================
        print()
        print("Select user type:")
        print("  1. Admin     - Automatic 8:00 AM to 5:00 PM schedule")
        print("  2. Employee  - Enter the employee's schedule")
        print()

        while True:
            user_type = input(
                "Enter 1 for Admin or 2 for Employee: "
            ).strip()

            if user_type == "1":
                is_admin = True
                break

            if user_type == "2":
                is_admin = False
                break

            print("ERROR: Please enter 1 or 2.")
            print()

        # ========================================================
        # 3. DTR AND BIOMETRICS
        # ========================================================
        print()

        if args.dtr:
            dtr_path = args.dtr
            args.dtr = None
        else:
            dtr_path = input(
                "Path to DTR file: "
            ).strip().strip('"')

        if args.biometrics:
            bio_path = args.biometrics
            args.biometrics = None
        else:
            bio_path = input(
                "Path to Biometrics file: "
            ).strip().strip('"')

        if not Path(dtr_path).exists():
            print(
                f"ERROR: DTR file not found: {dtr_path}"
            )
            print()
            continue

        if not Path(bio_path).exists():
            print(
                f"ERROR: Biometrics file not found: {bio_path}"
            )
            print()
            continue

        # ========================================================
        # 4. DATE RANGE
        # ========================================================
        start_date = (
            parse_date_value(args.start_date)
            if args.start_date
            else parse_date_value(DEFAULT_START_DATE)
        )

        end_date = (
            parse_date_value(args.end_date)
            if args.end_date
            else parse_date_value(DEFAULT_END_DATE)
        )

        if start_date is None or end_date is None:
            print("ERROR: Invalid date range.")
            print()
            continue

        # ========================================================
        # 5. SCHEDULE
        # ========================================================
        if is_admin:
            weekly_schedule = {
                weekday: {
                    "start": time(8, 0),
                    "end": time(17, 0),
                    "type": "FULL DAY",
                }
                for weekday in WEEKDAYS
            }

            print()
            print("Admin mode selected.")
            print("Automatic schedule: 8:00 AM - 5:00 PM")
            print()
        else:
            weekly_schedule = ask_weekday_schedule()

        # ========================================================
        # 6. LOAD FILES
        # ========================================================
        employee_id, dtr_days = load_dtr(
            dtr_path,
            default_year=start_date.year
        )

        bio_by_date = load_biometrics(
            bio_path,
            employee_id
        )

        filtered_days = filter_dtr_days(
            dtr_days,
            start_date,
            end_date
        )

        # ========================================================
        # 7. CHECK ATTENDANCE
        # ========================================================
        rows = []
        issue_count = 0

        for day in filtered_days:
            actual_weekday = day.actual_weekday

            daily_schedule = weekly_schedule.get(
                actual_weekday,
                {
                    "start": None,
                    "end": None,
                    "type": "NO CLASS",
                }
            )

            bio_entry = bio_by_date.get(
                day.date_value
            )

            remarks, has_issue = build_remarks(
                day,
                bio_entry,
                daily_schedule
            )

            if has_issue:
                issue_count += 1

            rows.append(
                {
                    "date_label": day.date_value.strftime(
                        "%B %d, %Y"
                    ),
                    "actual_weekday": actual_weekday,
                    "dtr_weekday": day.dtr_weekday,
                    "status": day.status,
                    "payroll_remarks": day.payroll_remarks,
                    "schedule_type": daily_schedule["type"],
                    "expected_start": daily_schedule["start"],
                    "expected_end": daily_schedule["end"],
                    "dtr_in": day.dtr_in,
                    "dtr_out": day.dtr_out,
                    "bio_in": (
                        bio_entry["in"]
                        if bio_entry
                        else None
                    ),
                    "bio_out": (
                        bio_entry["out"]
                        if bio_entry
                        else None
                    ),
                    "remarks": remarks,
                    "has_issue": has_issue,
                }
            )

        # ========================================================
        # 8. OUTPUT
        # ========================================================
        if args.output:
            output_path = args.output
            args.output = None
        else:
            safe_surname = re.sub(
                r'[<>:"/\\|?*]',
                "_",
                employee_surname
            ).strip(" .")

            if not safe_surname:
                safe_surname = "Employee"

            output_path = f"Payroll_Check_{safe_surname}.xlsx"

        write_output(
            output_path,
            rows
        )

        print()
        print("=" * 60)
        print("CHECK COMPLETE")
        print("=" * 60)
        print(
            f"Employee ID: {employee_id}"
        )
        print(
            f"Employee: {employee_surname}"
        )
        print(
            f"Date range: {start_date} to {end_date}"
        )
        print(
            f"Days checked: {len(rows)}"
        )
        print(
            f"Days flagged: {issue_count}"
        )
        print(
            f"Output: {output_path}"
        )

        if issue_count:
            print()
            print("FLAGGED DAYS:")
            print("-" * 60)

            for row in rows:
                if row["has_issue"]:
                    print(
                        f"{row['date_label']} "
                        f"({row['actual_weekday']}): "
                        f"{row['remarks']}"
                    )
        else:
            print()
            print("No issues were detected.")

        # ========================================================
        # 9. ANOTHER EMPLOYEE?
        # ========================================================
        print()
        print("=" * 60)

        while True:
            again = input(
                "Check another employee? (Y/N): "
            ).strip().upper()

            if again in ("Y", "YES"):
                break

            if again in ("N", "NO"):
                print()
                print("PAYROLL CHECKER CLOSED.")
                return

            print("ERROR: Please enter Y or N.")

if __name__ == "__main__":
    main()

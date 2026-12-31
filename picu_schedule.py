import io
import streamlit as st
import pandas as pd
import numpy as np 
import re
import xlsxwriter
import random
from openpyxl import load_workbook # Ensure load_workbook is imported
import io, zipfile
from docx import Document
from docx.shared import Pt
from docx.enum.section import WD_ORIENT
from datetime import timedelta
from xlsxwriter import Workbook as Workbook
from collections import defaultdict
from datetime import date, datetime, timedelta
import datetime as dt
from collections import Counter


NAME_SEP_RE = re.compile(r"[;\n]|(?:\s+and\s+)|(?:\s*&\s*)|(?:\s*/\s*)", re.IGNORECASE)

def fill_pre_rotation_attendings(provider_fields: dict, start_date, assignments_by_date: dict,
                                 first_att_keys, name_formatter):
    """
    If possible, set d_att01_1 and d_att02_1 using the FIRST attending
    from the day before start_date (typically Sunday). If not found, leave blank.
    """
    # default to blank
    provider_fields["d_att01_1"] = ""
    provider_fields["d_att02_1"] = ""

    prev_date = start_date - timedelta(days=1)
    day_data = assignments_by_date.get(prev_date)
    if not day_data:
        return  # nothing to do

    # Find first attending from the prior day (same logic you use elsewhere)
    prior_first = next(
        (day_data[k][0] for k in first_att_keys if k in day_data and day_data[k]),
        None
    )
    if prior_first:
        prior_first = name_formatter(prior_first)  # e.g., format_name
        provider_fields["d_att01_1"] = prior_first
        provider_fields["d_att02_1"] = prior_first


def propagate_d_att_blocks(provider_fields: dict):
    """
    Normalize d_att??_1 fields into canonical blocks:
      - d_att06_1 → days 03..09
      - d_att13_1 → days 10..16
      - d_att20_1 → days 17..23
      - d_att27_1 → days 24..27
    (Days 01–02 are handled separately by fill_pre_rotation_attendings.)
    """
    blocks = {
        "06": range(3, 10),   # 03..09
        "13": range(10, 17),  # 10..16
        "20": range(17, 24),  # 17..23
        "27": range(24, 28),  # 24..27
    }
    for center, days in blocks.items():
        src_key = f"d_att{center}_1"
        src_val = provider_fields.get(src_key, "")
        if isinstance(src_val, str) and src_val.strip():
            for d in days:
                provider_fields[f"d_att{d:02}_1"] = src_val



def format_name(name: str) -> str:
    """Convert 'Last, First [Middle]' → 'First [Middle] Last', else return stripped."""
    if not name or not isinstance(name, str):
        return name
    name = name.strip()
    # If the pattern is Last, First [Middle ...], flip it
    parts = [p.strip() for p in name.split(",")]
    if len(parts) >= 2:
        last = parts[0]
        first = " ".join(parts[1:]).strip()
        if first:  # avoid empty
            return f"{first} {last}".strip()
    return name

def expand_providers(cell_value: str) -> list:
    """
    Take a raw cell like:
      'Ceneviva, Gary; Even, Katelyn'  or
      'Beal, James\nSchneider, Beth'  or
      'Pinos, Emily & Kierys, Krista'
    → ['Gary Ceneviva', 'Katelyn Even', 'James Beal', 'Beth Schneider', 'Emily Pinos', 'Krista Kierys']
    """
    if cell_value is None:
        return []
    s = str(cell_value).strip()
    if not s:
        return []
    tokens = [t.strip() for t in NAME_SEP_RE.split(s) if t.strip()]
    return [format_name(t) for t in tokens]
    
def to_date_or_none(x):
    ts = pd.to_datetime(x, errors="coerce")
    if pd.isna(ts):
        return None
    return ts.date()  # always a datetime.date

def window_dates(all_dates, start_date):
    if isinstance(start_date, dt.date):
        # If it's a datetime, strip time → date
        sd = start_date if not isinstance(start_date, dt.datetime) else start_date.date()
    else:
        sd = to_date_or_none(start_date)
    if sd is None:
        return []

    end = sd + dt.timedelta(weeks=4)

    clean = []
    for d in all_dates:
        if isinstance(d, pd.Timestamp):
            if pd.isna(d):
                continue
            clean.append(d.date())
        elif isinstance(d, dt.datetime):
            clean.append(d.date())
        elif isinstance(d, dt.date):
            clean.append(d)
        else:
            dd = to_date_or_none(d)
            if dd:
                clean.append(dd)

    return [d for d in sorted(clean) if sd <= d < end]


    
APP_DAY = "app/fellow day 6:30a-6:30p"
APP_NIGHT = "app/fellow night 5p-7a"
APP_ON_CALL = "on-call 6:30a-6:30a"
DEFAULT_APP_EXCLUSIONS = ["Savanna Snyder"]


def app_names(names):
    """Keep QGenda order and count a provider only once per shift."""
    unique = {}
    for name in names:
        clean = " ".join(name.split())
        if clean:
            unique.setdefault(clean.casefold(), clean)
    return list(unique.values())


def app_exclusions(available):
    """Apply edits immediately. Only an explicit save changes app-wide defaults."""
    import json
    import os
    from pathlib import Path
    from tempfile import NamedTemporaryFile

    settings = Path(__file__).with_name("picu_app_exclusions.json")
    defaults = DEFAULT_APP_EXCLUSIONS
    try:
        saved = json.loads(settings.read_text(encoding="utf-8"))
        if not isinstance(saved, list) or not all(isinstance(n, str) for n in saved):
            raise ValueError("Expected a list of names.")
        defaults = app_names(saved)
    except FileNotFoundError:
        pass
    except (OSError, ValueError):
        st.warning("Could not read saved APP exclusions. Check the list below before exporting.")

    options = sorted(app_names(defaults + available), key=str.casefold)
    selected = st.multiselect(
        "Exclude APPs and fellows from all shifts",
        options=options, default=defaults, key="picu_app_exclusions",
        help="Remove a name once approved. Changes apply to all dates in this batch before slots are filled."
    )
    with st.expander("Save exclusions for future uploads"):
        st.caption("Saving changes the defaults for everyone using this app. The list is stored beside the script in picu_app_exclusions.json. A server reset may remove it.")
        if st.button("Save as default exclusions", key="save_picu_app_exclusions"):
            temp_path = None
            try:
                with NamedTemporaryFile("w", dir=settings.parent, delete=False, encoding="utf-8") as tmp:
                    temp_path = Path(tmp.name)
                    json.dump(selected, tmp, ensure_ascii=False)
                os.replace(temp_path, settings)
                st.success("APP and fellow exclusions saved.")
            except OSError:
                st.warning("Could not save to this server. Your selection still applies to this batch.")
            finally:
                if temp_path and temp_path.exists():
                    temp_path.unlink(missing_ok=True)
    return {name.casefold() for name in selected}


def app_shift_options(day_data, excluded):
    """Count raw candidates before exclusions. Keep on-call priority at night."""
    def eligible(names):
        return [name for name in names if name.casefold() not in excluded]

    days = app_names(day_data.get(APP_DAY, []))
    nights = app_names(day_data.get(APP_NIGHT, []))
    on_call = app_names(day_data.get(APP_ON_CALL, []))
    yield "d_app", days, eligible(days)

    # An on-call assignment supplies one provider, as in the original export.
    combined = app_names(on_call + nights)
    choices = app_names(eligible(on_call)[:1] + eligible(nights))
    if len(combined) >= 3:
        choices = eligible(combined)
    yield "n_app", combined, choices


def review_app_slots(assignments, day_numbers):
    """Choose once per calendar date and shift, shared by all students that day."""
    st.subheader("APP and fellow assignments")
    available = [name for day in assignments.values() for task in (APP_DAY, APP_NIGHT, APP_ON_CALL)
                 for name in day.get(task, [])]
    excluded = app_exclusions(available)
    slots, review, reduced = {}, [], []
    for day in sorted(day_numbers):
        for prefix, raw, choices in app_shift_options(assignments[day], excluded):
            if not raw:
                continue
            shift = "Day" if prefix == "d_app" else "Night"
            fields = ", ".join(f"{prefix}{i:02}" for i in sorted(day_numbers[day]))
            label = f"{day:%a %b %d, %Y} · {shift} · {fields}"
            # Keep original positions blank if exclusion leaves fewer than two.
            # Never emit a third field, even for overlapping calendar uploads.
            width = min(2, len(raw))
            slots[day, prefix] = (choices[:2] + ["", ""])[:width]
            if len(raw) >= 3:
                review.append((day, prefix, label, raw, choices))
            if len(choices) < width and any(n.casefold() in excluded for n in raw):
                reduced.append({"Shift": label, "Kept": ", ".join(choices) or "None",
                                "Excluded": ", ".join(n for n in raw if n.casefold() in excluded)})

    confirmed = True
    if review:
        unresolved = sum(len(choices) > 2 for _, _, _, _, choices in review)
        count = len(review)
        message = ("1 shift lists" if count == 1 else f"{count} shifts list") + " three or more APPs or fellows."
        if unresolved:
            message += f" Review the {unresolved} with more than two eligible providers before downloading."
        else:
            message += " Exclusions leave at most two eligible providers per shift. You can change their order below."
        st.warning(message)
        with st.expander("Review or change slot 1 and slot 2", expanded=bool(unresolved)):
            st.caption("The first two eligible names are preselected. Each change applies to all students on that date and shift.")
            review_area = st.container(height=400) if len(review) > 4 else st.container()
            with review_area:
                for day, prefix, label, raw, choices in review:
                    info, first_col, second_col = st.columns([1.7, 1, 1])
                    info.write(label)
                    info.caption("QGenda order · " + ", ".join(raw))
                    if not choices:
                        first_col.caption("All excluded")
                        continue
                    key = f"picu_{prefix}_{day.isoformat()}_{tuple(choices)}"
                    first = first_col.selectbox("Slot 1", choices, key=key + "_1")
                    remaining = [name for name in choices if name != first]
                    second = second_col.selectbox(
                        "Slot 2", remaining + [""], key=key + "_2_" + first,
                        format_func=lambda value: value or "Leave blank"
                    )
                    slots[day, prefix] = [first, second]
            if unresolved:
                decision = tuple((d.isoformat(), p, tuple(choices), tuple(slots[d, p]))
                                 for d, p, _, _, choices in review if len(choices) > 2)
                confirmed = st.checkbox("I reviewed the shifts with more than two eligible providers",
                                        key=f"picu_app_review_{hash(decision)}")
    if reduced:
        with st.expander(f"Shifts with an empty slot after exclusions ({len(reduced)})"):
            st.dataframe(pd.DataFrame(reduced), hide_index=True)
    return slots, confirmed


PRESENTER_DAYS = range(1, 28)
PRESENTER_FIELDS = ("shi", "ass", "p_att", "s_att", "p_app", "s_app")
PRESENTER_DAILY = [f"{field}{day:02}" for field in PRESENTER_FIELDS for day in PRESENTER_DAYS]
PRESENTER_WEEKLY = [f"wk{w}_{role}_{rank}" for role in ("att", "app")
                    for w in range(1, 5) for rank in ("p", "s")]
PRESENTER_DATES = ["d00"] + [f"d{i:02}" for i in range(2, 29)] + ["start_date"]
# These fields belong to the schedule in the destination project. Never include
# unrelated source forms, survey identifiers, timestamps or raw coverage fields.
PRESENTER_EXTRA = ["schedule_complete", "preceptorlist", "preceptorlist_2",
                   *PRESENTER_WEEKLY, "headshot_link"]


def presenter_read(upload):
    """Read a local REDCap export, preserving IDs, empty cells and free text."""
    if hasattr(upload, "seek"):
        upload.seek(0)
    filename = str(getattr(upload, "name", upload)).lower()
    if filename.endswith(".xlsx"):
        frame = pd.read_excel(upload, dtype=str, keep_default_na=False)
    else:
        frame = pd.read_csv(upload, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    frame.columns = frame.columns.str.strip().str.lower()
    if frame.columns.has_duplicates or "record_id" not in frame:
        raise ValueError("Use a raw export with unique field names and a record_id column.")
    frame["record_id"] = frame["record_id"].str.strip()
    if "start_date" in frame:
        frame["start_date"] = frame["start_date"].map(to_date_or_none)
    return frame.drop_duplicates().reset_index(drop=True)


def presenter_active(frame, effective):
    """Keep every rotation active on the selected date, including its final day."""
    earliest = effective - timedelta(days=27)
    return frame[frame["start_date"].between(earliest, effective)]


def presenter_headshot(record_id, source, headshots):
    if headshots is None:
        return str(source.get("student_headshot_link", "")).strip()
    matches = headshots.loc[headshots["record_id"] == record_id, "student_headshot_link"]
    links = matches.str.strip().replace("", pd.NA).dropna().unique()
    if len(links) > 1:
        raise ValueError(f"Conflicting headshot links for {record_id}. Keep one link per student.")
    return links[0] if len(links) else ""


def presenter_grid(start, source):
    return pd.DataFrame([
        {"Day": i, "Date": (start + timedelta(days=i-1)).strftime("%a %b %d"),
         **{field: source.get(f"{field}{i:02}", "") for field in PRESENTER_FIELDS}}
        for i in PRESENTER_DAYS
    ])


def presenter_row(slot, source, headshot):
    """Keep the posted schedule intact. Use the presenter's one-based calendar."""
    row = {"record_id": slot}
    row.update({key: source.get(key, "") for key in PRESENTER_DAILY})
    row.update({key: source[key] for key in PRESENTER_EXTRA if key in source})
    row["name"] = source.get("name", "")
    start = source["start_date"]
    for key in PRESENTER_DATES:
        offset = 0 if key == "start_date" else int(key[1:]) - 1
        value = to_date_or_none(source.get(key, ""))
        row[key] = (value or (start + timedelta(days=offset))).isoformat()
    row["student_headshot_link"] = headshot
    row["rosterpresent"] = "1"
    return row


def presenter_export(rows, clear_third=False):
    result = list(rows)
    # The original always posted current1 and current2. Touch current3 only
    # for a third student or when explicitly clearing a previous third student.
    while len(result) < (3 if clear_third else 2):
        result.append({"record_id": f"current{len(result)+1}", "rosterpresent": "0"})
    return pd.DataFrame(result).fillna("")


def presenter_student_pdf(row):
    """Render one active student's final Presenter row in the original letter layout."""
    from xml.sax.saxutils import escape
    from reportlab.lib.colors import HexColor
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.pagesizes import landscape, letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.pdfgen.canvas import Canvas
    from reportlab.platypus import Paragraph

    if str(row.get("rosterpresent")) != "1":
        raise ValueError("No active schedule for this student.")

    # The presentation starts on the date before shift 01 and ends on shift 27.
    # d28 is the next Sunday and has no corresponding shift in the source.
    date_keys = ["d00", "start_date"] + [f"d{i:02}" for i in range(2, 28)]
    dates = [date.fromisoformat(row[key]) for key in date_keys]
    if any(day != dates[0] + timedelta(days=i) for i, day in enumerate(dates)):
        raise ValueError("Check the rotation dates. They must be consecutive for this calendar.")

    result = io.BytesIO()
    width, height = landscape(letter)
    canvas = Canvas(result, pagesize=(width, height))
    title = f"{row['name'].strip()} PICU Acting Internship Schedule"
    canvas.setTitle(title)
    canvas.setLineWidth(0.5)
    left = 0.30 * inch
    full_width = width - 2 * left
    label_width = 1.35 * inch
    day_width = (full_width - label_width) / 7
    widths = [label_width] + [day_width] * 7
    top = height - left - 6

    def draw_band(values, color, inches, size=9, bold=False, assignment=False):
        nonlocal top
        band_height = inches * inch
        top -= band_height
        canvas.setFillColor(HexColor("#" + color))
        canvas.rect(left, top, full_width, band_height, fill=1, stroke=1)
        x = left
        for col, raw in enumerate(values):
            cell_width = full_width if len(values) == 1 else widths[col]
            if col:
                canvas.line(x, top, x, top + band_height)
            text = escape(str(raw).strip()).replace("\n", "<br/>")
            if text:
                font = "Helvetica-Bold" if bold or not col else "Helvetica"
                points = 6 if assignment and col else size
                # Fit long preceptor names and assignment text without truncation.
                while points >= 5:
                    style = ParagraphStyle("cell", fontName=font, fontSize=points,
                                           leading=points + 1, alignment=TA_CENTER)
                    cell = Paragraph(text, style)
                    _, used = cell.wrap(cell_width - 4, band_height)
                    if used <= band_height - 1:
                        cell.drawOn(canvas, x + 2, top + (band_height - used) / 2)
                        break
                    points -= 0.25
                else:
                    raise ValueError(f"Text is too long in {values[0] or 'provider row'}, column {col+1}. Shorten it for the one-page PDF.")
            x += cell_width

    draw_band([title], "c2e0f4", 0.26, size=12, bold=True)
    top -= 0.06 * inch
    weekdays = ("MON", "TUES", "WED", "THU", "FRI", "SAT", "SUN")
    draw_band([""] + [weekdays[d.weekday()] for d in dates[:7]], "ecf0f1", 0.20, bold=True)
    for week in range(1, 5):
        start = (week - 1) * 7
        if start:
            draw_band([""] * 8, "34495e", 0.06)
        draw_band([f"WEEK {week}"] + [d.strftime("%m-%d-%Y") for d in dates[start:start+7]],
                  "eccafa", 0.20, bold=True)
        # Keep the original three provider bands. Secondary attendings stay in the CSV.
        for field, label, color, inches in (
            ("p_att", row.get(f"wk{week}_att_p", ""), "feb783", 0.35),
            ("p_app", row.get(f"wk{week}_app_p", ""), "fbeeb8", 0.35),
            ("s_app", row.get(f"wk{week}_app_s", ""), "c79fc5", 0.35),
            ("shi", "STUDENT SHIFT HRS", "bfedd2", 0.20),
            ("ass", "ASSIGNMENTS", "ced4d9", 0.30),
        ):
            prior = "OFF" if field == "shi" else "-"
            values = [row.get(f"{field}{i:02}", "") if i else prior for i in range(start, start+7)]
            draw_band([label] + values, color, inches, assignment=(field == "ass"))
    canvas.showPage()
    canvas.save()
    return result.getvalue()


def presenter_pdf_downloads(rows):
    """Keep student files separate and make review available before CSV import."""
    students = [r for r in rows if r["rosterpresent"] == "1" and r["name"].strip()
                and any(r[key].strip() for key in PRESENTER_DAILY[:27])]
    if not students:
        return
    st.subheader("Student review")
    st.caption("Each PDF contains one student's schedule. Edit the schedule above to update both the PDF and the CSV.")
    for row in students:
        name = row["name"].strip()
        try:
            content = presenter_student_pdf(row)
        except ImportError:
            st.warning("PDF downloads need ReportLab. Add reportlab to requirements.txt or run python -m pip install reportlab.")
            return
        except ValueError as exc:
            st.warning(f"Could not create the PDF for {name}. {exc}")
            continue
        safe_name = re.sub(r'[^\w .\'-]', "_", name).strip(". ") or row["record_id"]
        st.download_button(
            f"Download PDF for {name} ({row['start_date']})", content,
            file_name=f"{safe_name} PICU AI Schedule.pdf", mime="application/pdf",
            key=f"pdf_{row['record_id']}_{row['start_date']}",
        )


def presenter_edit(source, key):
    start = source["start_date"]
    name = st.text_input("Student name", value=source["name"], key="name_"+key)
    grid = presenter_grid(start, source)
    with st.expander("Fill blank shifts by week"):
        weeks = st.columns(4)
        for w, col in enumerate(weeks):
            pattern = col.selectbox(f"Week {w + 1}", ["Leave blank", "Days Mon-Fri", "Days Mon-Sat",
                "Nights Mon-Thu", "OFF", "EXCUSED ABSENCE"], key=f"week_{w}_{key}")
            for j in range(w * 7, min(w * 7 + 7, 27)):
                if grid.at[j, "shi"] or pattern == "Leave blank":
                    continue
                weekday = (start + timedelta(days=j)).weekday()
                if pattern.startswith("Days"):
                    shift = "6AM-6PM" if weekday < (5 if pattern.endswith("Fri") else 6) else "OFF"
                elif pattern.startswith("Nights"):
                    shift = "5PM-6AM" if weekday < 4 else "OFF"
                else:
                    shift = pattern
                grid.at[j, "shi"] = shift
    labels = ["Shift", "Assessment", "Primary attending", "Secondary attending", "Primary APP/fellow", "Secondary APP/fellow"]
    edited = st.data_editor(grid, hide_index=True, disabled=["Day", "Date"],
        column_config=dict(zip(PRESENTER_FIELDS, labels)), key="grid_"+key, height=430)
    row = dict(source)
    row["name"] = name.strip()
    for field in PRESENTER_FIELDS:
        for day, value in enumerate(edited[field], 1):
            row[f"{field}{day:02}"] = str(value) if pd.notna(value) else ""
    if any(k.startswith(("d_att", "n_att", "d_app", "n_app")) for k in source):
        if st.checkbox("Fill blank provider fields from batch coverage for standard shifts",
                       key="coverage_"+key, value=False):
            for day in PRESENTER_DAYS:
                suffix = f"{day:02}"
                shift = row["shi" + suffix].upper().replace(" ", "")
                period = {"6AM-6PM": "d", "5PM-6AM": "n"}.get(shift)
                if not period:
                    continue
                for role in ("att", "app"):
                    for position, number in (("p", 1), ("s", 2)):
                        dest = f"{position}_{role}{suffix}"
                        if not row[dest] and not (period == "n" and role == "att" and number == 2):
                            row[dest] = source.get(f"{period}_{role}{suffix}_{number}", "")
            st.caption("Check the import preview. Coverage may differ from the student's assigned preceptors.")
    return row


def presenter_page():
    st.header("PICU AI Presenter")
    st.caption("Upload the raw Posted Schedule export from REDCap. Select a rotation to download individual student PDFs and the manual import CSV.")
    upload = st.file_uploader("Posted Schedule CSV or Excel file", type=["csv", "xlsx"],
                              key="presenter_schedule", help="You can also start with batch_import_full.csv and enter shifts here.")
    if upload is None:
        return
    with st.expander("Optional files"):
        headshot_file = st.file_uploader("Student Headshot CSV", type=["csv"], key="presenter_headshots",
                                        help="Use record_id and student_headshot_link from the student project.")
        details_file = st.file_uploader("Student roster or posted schedule to match by ID", type=["csv", "xlsx"],
                                       key="presenter_details", help="Useful if the first upload is a provider batch.")
    try:
        batch = presenter_read(upload)
        details = presenter_read(details_file) if details_file is not None else None
        headshots = presenter_read(headshot_file) if headshot_file is not None else None
    except (ValueError, UnicodeError, OSError, zipfile.BadZipFile) as exc:
        st.error(f"Check the uploaded file. {exc}")
        return
    if headshots is not None and "student_headshot_link" not in headshots:
        st.error("The headshot CSV needs student_headshot_link and record_id.")
        return
    if "start_date" not in batch:
        st.error("The schedule export needs start_date.")
        return
    valid = batch["start_date"].notna() & batch["record_id"].ne("")
    if "rosterpresent" in batch:
        valid &= ~batch["rosterpresent"].str.strip().str.lower().isin(["0", "no", "false"])
    batch = batch[valid]
    dates = sorted(batch["start_date"].unique())
    if not dates:
        st.error("No student rows with a valid start date were found.")
        return
    from zoneinfo import ZoneInfo
    today = datetime.now(ZoneInfo("America/New_York")).date()
    effective = today + timedelta(days=int(today.weekday() == 6))
    automatic = f"Current rotation ({effective:%m/%d/%Y})"
    custom = "Choose a date within a rotation"
    selected = st.selectbox("Rotation start date", [automatic] + dates + [custom],
                            format_func=lambda d: d if isinstance(d, str) else d.strftime("%m/%d/%Y"),
                            help="Current rotation uses today's date, or the following Monday on Sundays. Pick a start date to prepare another rotation.")
    if selected == custom:
        effective = st.date_input("Show students active on", value=effective, key="presenter_asof")
    if selected in (automatic, custom):
        group = presenter_active(batch, effective)
    else:
        group = batch[batch["start_date"] == selected]
    if group.empty:
        st.info("No active students for this date. Choose a rotation start date above.")
        return

    ids = group["record_id"].unique().tolist()
    default_ids = [rid for rid in ids if rid.lower() not in {"test", "testing"}]
    if len(default_ids) != len(ids):
        st.caption("Test records are unselected by default.")
    with st.expander("Change student selection or order"):
        chosen = st.multiselect("Students in presenter order", ids, default=default_ids,
                                key=f"presenter_ids_{selected}_{tuple(ids)}")
    if not chosen:
        st.info("Select at least one student.")
        return
    sources = []
    used_slots = set()
    for rid in chosen:
        match = group[group["record_id"] == rid]
        if len(match) != 1:
            st.error(f"More than one schedule matches {rid}. Resolve duplicate rows or select a specific rotation.")
            return
        source = match.iloc[0].to_dict()
        if details is not None:
            extra = details[details["record_id"] == rid]
            if "start_date" in extra:
                extra = extra[extra["start_date"] == source["start_date"]]
            if extra.empty and "start_date" in details:
                # Presenter IDs identify reusable slots, not students. Never
                # infer a student's identity from slot position or date alone.
                prior = details[(details["start_date"] == source["start_date"]) &
                                details["record_id"].str.fullmatch(r"current[1-9]\d*") &
                                ~details.index.isin(used_slots)]
                if "rosterpresent" in prior:
                    prior = prior[prior["rosterpresent"] == "1"]
                if not prior.empty:
                    selected_record = st.selectbox(
                        f"Match {rid} to a previous Presenter row", [None] + prior.index.tolist(),
                        format_func=lambda i: "No match" if i is None else
                            f"{prior.at[i, 'record_id']} · {prior.loc[i].get('name', '')}",
                        key=f"presenter_match_{source['start_date']}_{rid}"
                    )
                    if selected_record is not None:
                        used_slots.add(selected_record)
                        extra = prior.loc[[selected_record]]
            if len(extra) > 1:
                st.error(f"Multiple rows in the optional file match {rid}. Keep one per student and rotation.")
                return
            if len(extra):
                source.update({k: v for k, v in extra.iloc[0].items() if k != "record_id" and (v != "" or k not in source)})
        if not str(source.get("name", "")).strip():
            source["name"] = format_name(source.get("legal_name") or source.get("student_name") or "")
        try:
            link = presenter_headshot(rid, source, headshots)
        except ValueError as exc:
            st.error(str(exc))
            return
        sources.append((rid, source, link))

    n = len(sources)
    st.subheader(f"{n} student{'s' if n != 1 else ''} selected")
    needs_entry = any(not src["name"].strip() or not any(src.get(f"shi{i:02}", "").strip()
                      for i in PRESENTER_DAYS) for _, src, _ in sources)
    if needs_entry:
        st.info("The upload is missing student names or shifts. Add them below or upload the completed Posted Schedule.")
    edit = st.checkbox("Edit names, shifts, assignments or providers", value=needs_entry,
                       key=f"edit_{selected}_{needs_entry}")
    rows, summary = [], []
    ready = True
    for index, (rid, source, link) in enumerate(sources, 1):
        slot = f"current{index}"
        if edit:
            st.subheader(f"{slot} · {rid}")
            source = presenter_edit(source, f"{source['start_date']}_{rid}_{hash(tuple(source.items()))}")
        row = presenter_row(slot, source, link)
        rows.append(row)
        filled = sum(bool(row[f"shi{i:02}"].strip()) for i in PRESENTER_DAYS)
        summary.append({"Presenter": slot, "Student": row["name"], "Start": row["start_date"],
                        "Shift entries": f"{filled}/27", "Headshot": "Yes" if link else "No"})
        if not row["name"].strip() or not filled:
            st.warning(f"{rid} needs a name and a schedule before download.")
            ready = False
        elif filled < 27:
            st.warning(f"{rid} has {27-filled} blank shift days. These will stay blank in the import.")
    st.dataframe(pd.DataFrame(summary), hide_index=True)
    presenter_pdf_downloads(rows)
    if not ready:
        return
    st.subheader('REDCap import')
    if n > 3:
        st.warning("Your example has three presenter records. Check the destination before importing additional records.")
    clear_third = n < 3 and st.checkbox("Also deactivate current3 from an earlier rotation", value=False,
                                        help="If unchecked, any existing third record stays unchanged.")
    result = presenter_export(rows, clear_third)
    if n == 1:
        st.caption("current2 is included with rosterpresent set to 0.")
    if not all(row["student_headshot_link"] for row in rows):
        st.caption("Unmatched student headshot links are blank. Upload the optional Student Headshot CSV to include them.")
    with st.expander("Preview CSV"):
        st.dataframe(result, hide_index=True)
    st.download_button("Download Presenter CSV", result.to_csv(index=False).encode("utf-8"),
                       "picu_ai_current_schedule.csv", "text/csv")
    st.caption("In the Presenter project, use the Data Import Tool. To clear old values, allow blanks to overwrite existing data. Check the preview before committing, including blank headshot links.")


st.set_page_config(page_title="Batch Preceptor → REDCap Import", layout="wide")
st.title("Batch Preceptor → REDCap Import Generator")

# ─── Sidebar mode selector ─────────────────────────────────────────────────────
mode = st.sidebar.radio("What do you want to do?", ("Roster_HMC","Format OPD + Summary","PICU AI Presenter","OASIS Evaluation","Preceptor Matching"))

# ─── Sidebar mode selector ─────────────────────────────────────────────────────

if mode == "PICU AI Presenter":
    presenter_page()

elif mode == "Format OPD + Summary":
    # ─── Inputs ────────────────────────────────────────────────────────────────────
    required_keywords = ["department of pediatrics"]
    found_keywords = set()
    
    schedule_files = st.file_uploader(
        "1) Upload one or more QGenda calendar Excel(s)",
        type=["xlsx", "xls"],
        accept_multiple_files=True
    )
    
    if schedule_files:
        for file in schedule_files:
            try:
                df = pd.read_excel(file, sheet_name=0, header=None)
                cell_values = df.astype(str)\
                                .apply(lambda x: x.str.lower())\
                                .values.flatten().tolist()
                for keyword in required_keywords:
                    if any(keyword in val for val in cell_values):
                        found_keywords.add(keyword)
            except Exception as e:
                st.error(f"Error reading {file.name}: {e}")
    
        missing = [k for k in required_keywords if k not in found_keywords]
        if missing:
            st.warning(f"Missing required calendar(s): {', '.join(missing)}")
        else:
            st.success("All required calendars uploaded and verified by content.")
    
    student_file = st.file_uploader(
        "2) Upload REDCap rotation list CSV with record_id and start_date",
        type=["csv"]
    )
    
    record_id = "peds_clerkship"
    
    if not schedule_files or not student_file or not record_id:
        st.info("Please upload schedule Excel(s) and student CSV to proceed.")
        st.stop()
    
    # ─── Prep: Date regex & Hope Drive maps ────────────────────────────────────────
    date_pat = re.compile(r'^[A-Za-z]+ \d{1,2}, \d{4}$')
    base_map = {
        "1st picu attending 7:30a-4p":        "d_att",
        "1st picu attending 7:30a-2p":        "d_att",
        "1st picu attending 7:30a-5p":        "d_att",

        "2nd picu attending 7:45a-12p":       "d_att",

        "picu attending pm call 2p-8a":       "n_att",
        "picu attending pm call 4p-8a":       "n_att",
        "picu attending pm call 5p-11:30a":   "n_att",
        "picu attending pm call 5p-8a":       "n_att",
        
        APP_DAY:       "d_app",
        APP_NIGHT:     "n_app",
        APP_ON_CALL:   "n_app",
    }

    FIRST_ATT_KEYS = {"1st picu attending 7:30a-4p", "1st picu attending 7:30a-2p", "1st picu attending 7:30a-5p"}
    SECOND_ATT_KEYS = {"2nd picu attending 7:45a-12p"}
    
    # ─── 1. Aggregate schedule assignments by date ────────────────────────────────
    assignments_by_date = {}
    night_attendings = defaultdict(list)
    for file in schedule_files:
        df = pd.read_excel(file, header=None, dtype=str)
        # find all date headers
        date_positions = []
        for r in range(df.shape[0]):
            for c in range(df.shape[1]):
                val = str(df.iat[r,c]).strip().replace("\xa0"," ")
                if date_pat.match(val):
                    try:
                        d = pd.to_datetime(val).date()
                        date_positions.append((d,r,c))
                    except:
                        pass
        # pick topmost row per date
        unique = {}
        for d,r,c in date_positions:
            if d not in unique or r < unique[d][0]:
                unique[d] = (r,c)
        
        for d, (row0,col0) in unique.items():
            grp = assignments_by_date.setdefault(d, {des: [] for des in base_map})
            for r in range(row0+1, df.shape[0]):
                raw = str(df.iat[r, col0]).strip().replace("\xa0", " ")
                if not raw or date_pat.match(raw):
                    break
                desc = raw.lower()
                if desc not in grp or col0 + 1 >= df.shape[1]:
                    continue
                prov = df.iat[r, col0 + 1]
                if pd.isna(prov):
                    continue
                for person in expand_providers(prov):
                    if base_map[desc] == "n_att":
                        # Preserve calendar order across shift times and uploaded files.
                        if person not in night_attendings[d]:
                            night_attendings[d].append(person)
                    else:
                        grp[desc].append(person)

    # ─── 2. Read student list ─────────────────────────────────────────────────────
    students_df = pd.read_csv(student_file, dtype=str)
    
    # ─── 3. Build REDCap rows (one per student, with per-student 4-week window) ───
    all_dates = sorted(assignments_by_date.keys())
    
    if "record_id" not in students_df.columns:
        st.error("The student CSV must include a 'record_id' column.")
        st.stop()
    if "start_date" not in students_df.columns:
        st.error("The student CSV must include a 'start_date' column.")
        st.stop()
    
    single_night = st.checkbox(
        "Keep only the first night attending per day",
        value=True,
        help="Uses the first name in upload and calendar order. Clear to include additional night attendings."
    )
    # Collect just the calendar dates that will appear in the batch. Shared
    # shifts get one set of dropdowns, even when rotations overlap.
    student_windows = []
    day_numbers = defaultdict(set)
    for _, srow in students_df.iterrows():
        rid = str(srow["record_id"]).strip() if pd.notna(srow["record_id"]) else ""
        sd = to_date_or_none(srow["start_date"])
        if not rid or sd is None:
            continue
        dates_for_student = window_dates(all_dates, sd)[:27]
        if not dates_for_student:
            continue
        student_windows.append((rid, sd, dates_for_student))
        for index, day in enumerate(dates_for_student, 1):
            day_numbers[day].add(index)

    if not student_windows:
        st.info("No valid student rotations overlap the uploaded calendars.")
        st.stop()
    app_slots, app_reviewed = review_app_slots(assignments_by_date, day_numbers)

    extra_nights = {}
    rows = []
    for rid, sd, dates_for_student in student_windows:
        # Build provider fields for this student's window only
        provider_fields = {}
        for day_idx, date in enumerate(dates_for_student, start=1):  # 00, 01, ...
            day_suffix = f"{day_idx:02}"
            day_data = assignments_by_date.get(date, {})
    
            # Pin first & second attending
            first_att = next((day_data[k][0] for k in FIRST_ATT_KEYS if k in day_data and day_data[k]),None)
            if first_att:
                provider_fields[f"d_att{day_suffix}_1"] = format_name(first_att)
    
            second_att = next((day_data[k][0] for k in SECOND_ATT_KEYS if k in day_data and day_data[k]),None)

            if second_att:
                provider_fields[f"d_att{day_suffix}_2"] = format_name(second_att)
    
            nights = night_attendings.get(date, [])
            if single_night and len(nights) > 1:
                extra_nights[date] = nights
            for i, name in enumerate(nights[:1] if single_night else nights, start=1):
                provider_fields[f"n_att{day_suffix}_{i}"] = name

            for prefix in ("d_app", "n_app"):
                for i, name in enumerate(app_slots.get((date, prefix), []), start=1):
                    provider_fields[f"{prefix}{day_suffix}_{i}"] = name

        # 1) Fill 01/02 from the prior day (Sunday) if available
        fill_pre_rotation_attendings(
            provider_fields=provider_fields,
            start_date=sd,
            assignments_by_date=assignments_by_date,
            first_att_keys=FIRST_ATT_KEYS,
            name_formatter=format_name,   # your helper
        )
        
        # After building all day-specific provider_fields for this student... takes Saturday Attending and make sure that attending is primary. 
        propagate_d_att_blocks(provider_fields)
    
        # Build the student row
        row = {
            "record_id": rid,
            "start_date": sd.strftime("%Y-%m-%d"),  # keep the original string as provided
        }
        row.update(provider_fields)
        rows.append(row)
    
    # ─── 4. Display & download ────────────────────────────────────────────────────
    if extra_nights:
        with st.expander(f"Review additional night attendings omitted on {len(extra_nights)} date(s)"):
            st.dataframe(pd.DataFrame([
                {"Date": d.isoformat(), "Kept": names[0], "Omitted": ", ".join(names[1:])}
                for d, names in sorted(extra_nights.items())
            ]))

    out_df = pd.DataFrame(rows)
    ignored_columns = st.multiselect(
        "Exclude columns from the REDCap CSV",
        options=sorted(c for c in out_df.columns if c not in {"record_id", "start_date"}),
        help="Choose any provider columns to remove from the preview and download for this export."
    )
    out_df = out_df.drop(columns=ignored_columns)
    csv_full = out_df.to_csv(index=False).encode("utf-8")
    
    st.subheader("✅ Full REDCap Import Preview")
    st.dataframe(out_df)
    if app_reviewed:
        st.download_button("⬇️ Download Full CSV", csv_full, "batch_import_full.csv", "text/csv")
    else:
        st.info("Review and confirm the APP/fellow selections above to download the CSV.")


elif mode == "Roster_HMC":
    st.header("🔖 Roster_HMC")
    st.markdown("[🔗 Roster Website](https://oasis.pennstatehealth.net/admin/course/roster/)")

    # upload exactly one CSV
    roster_file = st.file_uploader("Upload exactly one Roster CSV",type=["csv"],accept_multiple_files=False,key="roster")
    
    if not roster_file:
        st.stop()

    # read as CSV
    df_roster = pd.read_csv(roster_file, dtype=str)

    df_roster.columns = df_roster.columns.str.strip()

    # map your columns to REDCap-friendly names
    rename_map = {
        "#":                              "row_number",
        "Student":                        "student",
        "Legal Name":                     "legal_name",
        "Previous Name":                  "previous_name",
        "Username":                       "username",
        "Confidential":                   "confidential",
        "External ID":                    "record_id",
        "Email Address":                  "email",
        "Phone":                          "phone",
        "Pager":                          "pager",
        "Mobile":                         "mobile",
        "Gender":                         "gender",
        "Pronouns":                       "pronouns",
        "Ethnicity":                      "ethnicity",
        "Designation":                    "designation",
        "AAMC ID":                        "aamc_id",
        "USMLE ID":                       "usmle_id",
        "Home School":                    "home_school",
        "Campus":                         "campus",
        "Date of Birth":                  "date_of_birth",
        "Emergency Contact":              "emergency_contact",
        "Emergency Phone":                "emergency_phone",
        "Primary Academic Department":    "primary_academic_department",
        "Secondary Academic Department":  "secondary_academic_department",
        "Academic Type":                  "academic_type",
        "Primary Site":                   "primary_site",
        "NBME":                           "nbme_score",
        "PSU ID":                         "psu_id",
        "Productivity Specialty":         "productivity_specialty",
        "Grade":                          "grade",
        "Status":                         "status",
        "Student Level":                  "student_level",
        "Track":                          "track",
        "Location":                       "location",
        "Start Date":                     "start_date",
        "End Date":                       "end_date",
        "Weeks":                          "weeks",
        "Credits":                        "credits",
        "Enrolled":                       "enrolled",
        "Actions":                        "actions",
        "Aprv By":                     "approved_by"
    }
    df_roster = df_roster.rename(columns=rename_map)

    # keep only those renamed columns (in this exact order)
    df_roster = df_roster[list(rename_map.values())]

    # move record_id to the front
    cols = ["record_id"] + [c for c in df_roster.columns if c != "record_id"]
    df_roster = df_roster[cols]

    # add REDCap repeater - dont need
    #df_roster["redcap_repeat_instrument"] = "roster"
    #df_roster["redcap_repeat_instance"]   = df_roster.groupby("record_id").cumcount() + 1

    # ─── split “student” into last_name / first_name ─────────────────────────
    # 1) drop everything after the semicolon
    name_only = df_roster["student"].str.split(";", n=1).str[0]
    # 2) split on comma into last / first
    parts = name_only.str.split(",", n=1, expand=True)
    df_roster["lastname"]  = parts[0].str.strip()
    df_roster["firstname"] = parts[1].str.strip()

    df_roster["name"] = df_roster["firstname"] + " " + df_roster["lastname"]

    df_roster["legal_name"] = df_roster["lastname"] + ", " + df_roster["firstname"] + " (MD)" 

    df_roster["email_2"] = df_roster["record_id"] + "@psu.edu"

    #legal name ... legal_name
    
    # 3) (optional) drop the original combined column
    renamed_cols_a = ["row_number","student","previous_name","username","confidential","phone","pager","mobile","gender","pronouns","ethnicity","designation","usmle_id","home_school"]
    renamed_cols_b = ["campus","date_of_birth","emergency_contact","emergency_phone","primary_academic_department","secondary_academic_department","academic_type","primary_site","nbme_score"]
    renamed_cols_c = ["productivity_specialty","grade","status","student_level","weeks","credits","enrolled","actions","approved_by"]

    renamed_cols = renamed_cols_a + renamed_cols_b + renamed_cols_c

    df_roster.drop(columns=renamed_cols, errors="ignore", inplace=True)

    #DUE DATES
    # ─── 1) Ensure start_date and end_date are datetime ─────────────────────────
    def parse_roster_dates(series, col_name):
        raw = series.astype(str).str.strip()
    
        # Treat blanks / obvious missing values as missing
        raw = raw.replace({"": pd.NA, "nan": pd.NA, "NaT": pd.NA, "None": pd.NA})
    
        # Newer pandas supports format="mixed"; older pandas may not
        try:
            parsed = pd.to_datetime(raw, errors="coerce", format="mixed")
        except TypeError:
            parsed = pd.to_datetime(raw, errors="coerce")
    
        bad_mask = raw.notna() & parsed.isna()
        if bad_mask.any():
            st.error(f"Some values in '{col_name}' could not be parsed as dates.")
            st.dataframe(
                df_roster.loc[bad_mask, ["record_id", "student", col_name]],
                use_container_width=True
            )
            st.stop()
    
        return parsed
    
    
    df_roster["start_date"] = parse_roster_dates(df_roster["start_date"], "start_date")
    df_roster["end_date"]   = parse_roster_dates(df_roster["end_date"], "end_date")
    
    # ─── 2) Compute first Sunday on/after start_date ────────────────────────────
    days_to_sunday = (6 - df_roster["start_date"].dt.weekday) % 7
    first_sunday   = df_roster["start_date"] + pd.to_timedelta(days_to_sunday, unit="D")
    
    # ─── 3) Create quiz_due_1 … quiz_due_4 ──────────────────────────────────────
    for n in range(1, 5):
        df_roster[f"quiz_due_{n}"] = first_sunday + pd.Timedelta(weeks=(n - 1))
    
    # ─── 4) Alias assignment & doc-assignment due dates ─────────────────────────
    df_roster["ass_middue_date"]   = df_roster["quiz_due_2"]
    df_roster["ass_due_date"]      = df_roster["quiz_due_4"]
    df_roster["docass_due_date_1"] = df_roster["quiz_due_2"]
    df_roster["docass_due_date_2"] = df_roster["quiz_due_4"]
    
    # ─── 5) Grade due date: 6 weeks after end_date ──────────────────────────────
    df_roster["grade_due_date"] = df_roster["end_date"] + pd.Timedelta(weeks=6)

    # ─── 6) Normalize all due dates to 23:59 with no seconds ─────────────────
    due_cols = [
        "quiz_due_1","quiz_due_2","quiz_due_3","quiz_due_4",
        "ass_middue_date","ass_due_date",
        "docass_due_date_1","docass_due_date_2",
        "grade_due_date"
    ]

    for col in due_cols:
        df_roster[col] = (df_roster[col].dt.normalize() + pd.Timedelta(hours=23, minutes=59)).dt.strftime("%m-%d-%Y 23:59")

    df_roster["start_date"] = df_roster["start_date"].dt.strftime('%Y-%m-%d')  
    df_roster["end_date"] = df_roster["end_date"].dt.strftime('%Y-%m-%d')

    df_roster.drop(columns=due_cols, errors="ignore", inplace=True)
  
    df_roster["student_demographics_complete"] = 2 

    if len(df_roster) > 5:
      df_roster = pd.concat(
          [df_roster, df_roster.iloc[[5]].assign(record_id="testing")],
          ignore_index=True
      )
    
    df_roster["multiple_student"] = df_roster.groupby("start_date")["start_date"].transform("count").gt(1).astype(int) + 1

    df_roster.drop(columns=[c for c in due_cols if c != "grade_due_date"],errors="ignore",inplace=True)
    # preview + download
    st.dataframe(df_roster, height=400)
    
    st.download_button("📥 Download formatted Roster CSV",df_roster.to_csv(index=False).encode("utf-8"),file_name="roster_formatted.csv",mime="text/csv")

    #df_roster["student_demographics_complete"] = 2

    #dfx = df_roster[['record_id','student_demographics_complete']]
  
    #st.download_button("📥 Download Survey Link Activation",dfx.to_csv(index=False).encode("utf-8"),file_name="survey_link_activation.csv",mime="text/csv")

elif mode == "OASIS Evaluation":
    st.header("📋 OASIS Evaluation Formatter")
    st.markdown("[Open OASIS Clinical Assessment of Student Setup](https://oasis.pennstatehealth.net/admin/course/e_manage/student_performance/setup_analysis_report.html)")

    uploaded = st.file_uploader("Upload your raw OASIS CSV", type="csv", key="oasis")
    if not uploaded:
        st.stop()

    df = pd.read_csv(uploaded, dtype=str)

    # 自动把 "Course ID"→"course_id", "1 Question Number"→"q1_question_number", …
    def rename_oasis(col: str) -> str:
        col = col.strip()
        m = re.match(r"^(\d+)\s+(.+)$", col)
        if m:
            num, rest = m.groups()
            return f"q{num}_{rest.lower().replace(' ', '_')}"
        return col.lower().replace(" ", "_")

    df.columns = [rename_oasis(c) for c in df.columns]

    # build master_cols
    front = [
        "record_id","course_id","department","course","location",
        "start_date","end_date","course_type","student","student_username",
        "student_external_id","student_designation","student_email",
        "student_aamc_id","student_usmle_id","student_gender","student_level",
        "student_default_classification","evaluator","evaluator_username",
        "evaluator_external_id","evaluator_email","evaluator_gender",
        "who_completed","evaluation","form_record","submit_date"
    ]
    q_sufs = [
        "question_number","question_id","question","answer_text",
        "multiple_choice_order","multiple_choice_value","multiple_choice_label"
    ]
    questions = [f"q{i}_{s}" for i in range(1,20) for s in q_sufs]
    tail = ["oasis_eval_complete"]
    master_cols = front + questions + tail

    # reorder (will KeyError if you missed any)
    df = df.reindex(columns=master_cols)

    # inject REDCap fields
    df["record_id"]                = df["student_external_id"]
    df["redcap_repeat_instrument"] = "oasis_eval"
    df["redcap_repeat_instance"]   = df.groupby("record_id").cumcount() + 1

    # final column order
    keep_front = ["record_id","redcap_repeat_instrument","redcap_repeat_instance"]
    rest       = [c for c in master_cols if c not in keep_front]
    df = df.reindex(columns=keep_front + rest)


    # 8) remove student & location
    df = df.drop(columns=["student","location","start_date","end_date","location"]) #Cannot have these columns in the repeating instrument. 

    df["oasis_eval_complete"] = 2 
    
    st.dataframe(df, height=400)
    st.download_button(
        "📥 Download formatted OASIS CSV",
        df.to_csv(index=False).encode("utf-8"),
        file_name="oasis_eval_formatted.csv",
        mime="text/csv",
    )

elif mode == "Preceptor Matching":
    st.header("🔖 Preceptor Matching")
    st.markdown("[OASIS Preceptor Matching](https://oasis.pennstatehealth.net/admin/course/e_manage/manage_evaluators.html)")

    # upload exactly one CSV
    preceptor_file = st.file_uploader(
        "Upload exactly one Preceptor Matching CSV",
        type=["csv"],
        accept_multiple_files=False,
        key="preceptor"
    )
    if not preceptor_file:
        st.stop()

    # read
    df_pmx = pd.read_csv(preceptor_file, dtype=str)

    # drop the unwanted Delete column
    if "Delete" in df_pmx.columns:
        df_pmx = df_pmx.drop(columns=["Delete"])

    # rename only the REDCap-friendly columns
    rename_map = {
        "Start Date":                    "start_date",
        "End Date":                      "end_date",
        "Location":                      "location",
        "Faculty Name":                  "faculty_name",
        "Faculty Username":              "faculty_username",
        "Faculty External ID":           "faculty_external_id",
        "Faculty Email":                 "faculty_email",
        "Type of Association":           "type_of_association",
        "Student Name":                  "student_name",
        "Student Username":              "student_username",
        "Student External ID":           "record_id",
        "Student Email":                 "student_email",
        "Evaluation Period Start Date":  "eval_period_start_date",
        "Evaluation Period End Date":    "eval_period_end_date",
        "Classification":                "classification",
        "Student Activity":              "student_activity",
        "Manual Evaluations":            "manual_evaluations",
    }
    df_pmx = df_pmx.rename(columns=rename_map)

    # keep only those columns, in that exact order
    df_pmx = df_pmx[list(rename_map.values())]

    # move record_id to front
    df_pmx = df_pmx[["record_id"] + [c for c in df_pmx.columns if c != "record_id"]]

    # add REDCap repeater fields
    df_pmx["redcap_repeat_instrument"] = "oasis_eval"
    df_pmx["redcap_repeat_instance"]   = df_pmx.groupby("record_id").cumcount() + 1

    df_pmx = df_pmx.drop(columns=["start_date","end_date","location","student_name","student_username","student_email"])

    # ─── normalize manual_evaluations to one per row ────────────────────
    # split on "|" into lists
    df_pmx["manual_evaluations"] = df_pmx["manual_evaluations"] \
        .fillna("") \
        .str.split("|")
    
    # explode so each list element gets its own row
    df_pmx = df_pmx.explode("manual_evaluations")
    
    # remove leading "*" and any extra whitespace
    df_pmx["manual_evaluations"] = df_pmx["manual_evaluations"] \
        .str.lstrip("*") \
        .str.strip()

        # ─── drop unwanted categories ───────────────────────────────────────
    to_drop = ["Clinical Teaching Eval", "Mid-Cycle Feedback"]
    df_pmx = df_pmx[~df_pmx["manual_evaluations"].isin(to_drop)]

    # get all unique manual_evaluations values
    opts = df_pmx["manual_evaluations"].dropna().unique().tolist()
    
    # multiselect defaulting to all, so you can deselect any you don’t want
    selected = st.multiselect(
        "Filter by manual_evaluations:",
        options=opts,
        default=opts
    )
    
    # filter the DataFrame to only those values
    df_pmx = df_pmx[df_pmx["manual_evaluations"].isin(selected)]


    # preview + download
    st.dataframe(df_pmx, height=400)
    st.download_button(
        "📥 Download formatted Preceptor Matching CSV",
        df_pmx.to_csv(index=False).encode("utf-8"),
        file_name="preceptor_matching_formatted.csv",
        mime="text/csv",
    )

elif mode == "Survey Codes":
    import io
    import pandas as pd
    import streamlit as st

    st.subheader("Build Survey Codes File (3 sources)")

    # --- Uploads ---
    part_file = st.file_uploader(
        "1) Upload Redcap Survey Participant List: https://redcap.ctsi.psu.edu/redcap_v15.0.31/Surveys/invite_participants.php?pid=18276&participant_list=1&survey_id=79975&event_id=136595",
        type=["csv"]
    )
    rot_file = st.file_uploader(
        "2) Upload Rotation List: https://redcap.ctsi.psu.edu/redcap_v15.0.31/DataExport/index.php?pid=18276&report_id=64835",
        type=["csv"]
    )

    link_file = st.file_uploader(
        "3) Upload Survey Links CSV: https://redcap.ctsi.psu.edu/redcap_v15.0.31/Surveys/invite_participants.php?pid=18276&participant_list=1&survey_id=80582&event_id=136595",
        type=["csv"],
        help="Export that contains the Survey Link column"
    )

    cdi_file = st.file_uploader(
        "4) Upload CDI Survey Links CSV: https://redcap.ctsi.psu.edu/redcap_v15.0.31/Surveys/invite_participants.php?pid=18276&participant_list=1&survey_id=80605&event_id=136595",
      type=["csv"],
      help="Export that contains the Survey Link column")

    if part_file and rot_file and link_file and cdi_file:
        # Read
        part = pd.read_csv(part_file, dtype=str)
        rot = pd.read_csv(rot_file, dtype=str)
        links = pd.read_csv(link_file, dtype=str)
        cdi = pd.read_csv(cdi_file, dtype=str)

        # Pick out only the columns you want
        rot_cols = rot[["record_id", "legal_name", "start_date"]]
        part_cols = part[["Survey Access Code"]].rename(columns={"Survey Access Code": "access_code"})
        link_cols = links[["Survey Link"]].rename(columns={"Survey Link": "survey_link_schedule"})
        cdi_cols = cdi[["Survey Link"]].rename(columns={"Survey Link": "survey_link_cdi"})

        # Combine side by side
        final_df = pd.concat([rot_cols, part_cols, link_cols,cdi_cols], axis=1)

        # Preview
        st.write("Preview (first 20 rows):")
        st.dataframe(final_df.head(20), use_container_width=True)

        # Download
        out_buf = io.StringIO()
        final_df.to_csv(out_buf, index=False)
        st.download_button(
            "⬇️ Download Survey Codes CSV",
            data=out_buf.getvalue(),
            file_name="survey_codes.csv",
            mime="text/csv"
        )

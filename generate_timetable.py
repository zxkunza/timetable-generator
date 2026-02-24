from datetime import datetime, timedelta
from math import floor, ceil
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


COURSES = [
    ("電子實習", "邱聰輝", "週一", "08:00", "10:50"),
    ("嵌入式系統實務", "王得貴", "週一", "11:00", "11:50"),
    ("嵌入式系統實務", "王得貴", "週一", "13:00", "14:50"),
    ("體育(四)桌球", "陳建彰", "週一", "15:00", "16:50"),
    ("微處理機應用實務", "羅慶權", "週二", "11:00", "11:50"),
    ("雲端化無線存取網路實務", "劉恩成", "週二", "13:00", "15:50"),
    ("人工智慧概論", "賴文政", "週三", "08:00", "09:00"),
    ("工程數學(二)", "郭慶祥", "週三", "09:00", "10:50"),
    ("專題製作(一)", "邱機平", "週三", "15:00", "16:50"),
    ("英語聽講(高級)(二)", "吳秉潔", "週四", "08:00", "09:50"),
    ("微處理機應用實務", "羅慶權", "週四", "10:00", "11:50"),
    ("自動控制與實習", "謝飛虎", "週四", "13:00", "16:50"),
    ("科技英文閱讀與寫作訓練(四)", "簡珮玲", "週四", "17:00", "17:50"),
    ("工程數學(二)", "郭慶祥", "週五", "08:00", "08:50"),
    ("人工智慧概論", "賴文政", "週五", "09:00", "10:50"),
]

WEEKDAYS = ["週一", "週二", "週三", "週四", "週五"]


def time_to_minutes(tstr):
    h, m = map(int, tstr.split(":"))
    return h * 60 + m


def minutes_to_hhmm(m):
    h = m // 60
    mm = m % 60
    return f"{h:02d}:{mm:02d}"


def build_time_slots(courses):
    starts = [time_to_minutes(c[3]) for c in courses]
    ends = [time_to_minutes(c[4]) for c in courses]
    min_start = min(starts)
    max_end = max(ends)
    start_hour = floor(min_start / 60)
    end_hour = ceil(max_end / 60)
    slots = []
    for h in range(start_hour, end_hour):
        s = h * 60
        e = (h + 1) * 60
        slots.append((s, e))
    return slots


def overlaps(a_start, a_end, b_start, b_end):
    return a_start < b_end and a_end > b_start


def create_timetable(courses, filename="timetable.xlsx"):
    slots = build_time_slots(courses)
    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # header
    ws.cell(row=1, column=1, value="時間")
    for i, day in enumerate(WEEKDAYS, start=2):
        ws.cell(row=1, column=i, value=day)

    # write time slot labels
    for idx, (s, e) in enumerate(slots, start=2):
        ws.cell(row=idx, column=1, value=f"{minutes_to_hhmm(s)}~{minutes_to_hhmm(e)}")

    # prepare occupancy map
    occupancy = {d: [None] * len(slots) for d in WEEKDAYS}
    conflicts = []

    # style helpers
    align = Alignment(horizontal="center", vertical="center", wrap_text=False)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    red_fill = PatternFill(fill_type="solid", fgColor="FF9999")

    for course in courses:
        name, teacher, day, start_s, end_s = course
        if day not in WEEKDAYS:
            continue
        cs = time_to_minutes(start_s)
        ce = time_to_minutes(end_s)
        # find slot indices overlapping
        indices = [i for i, (s, e) in enumerate(slots) if overlaps(cs, ce, s, e)]
        if not indices:
            # course outside visible slots
            continue
        day_list = occupancy[day]
        conflict_found = False
        for i in indices:
            if day_list[i] is not None:
                conflict_found = True
                conflicts.append((day, minutes_to_hhmm(slots[i][0]) + "~" + minutes_to_hhmm(slots[i][1]), name, day_list[i]["name"]))
            else:
                day_list[i] = {"name": name, "teacher": teacher}

        # merge cells for the course
        col = WEEKDAYS.index(day) + 2
        start_row = indices[0] + 2
        end_row = indices[-1] + 2
        top_cell = ws.cell(row=start_row, column=col)
        # ensure teacher title (append '老師' if not present)
        teacher_title = teacher if ("老師" in teacher or "教授" in teacher) else f"{teacher}老師"
        top_cell.value = f"{name} / {teacher_title}"
        top_cell.alignment = align
        top_cell.border = border
        if start_row != end_row:
            ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)
            # apply styles to all merged cells
            for r in range(start_row, end_row + 1):
                c = ws.cell(row=r, column=col)
                c.alignment = align
                c.border = border
        else:
            top_cell.alignment = align
            top_cell.border = border

        # ensure merged (or single) cell content displays as two lines and is centered
        # (merged cells only show value in top-left cell; alignment applied above)

        # if conflict found, fill merged area red
        if conflict_found:
            for r in range(start_row, end_row + 1):
                c = ws.cell(row=r, column=col)
                c.fill = red_fill

    # enforce alignment, wrap and border for all content cells
    for r in range(2, 2 + len(slots)):
        for i, day in enumerate(WEEKDAYS, start=2):
            c = ws.cell(row=r, column=i)
            # if part of a merged cell, alignment/border already applied, but re-apply to be safe
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
            c.border = border

    # mark any individual conflicting occupied slots (in case multiple different courses overlapped a slot)
    # iterate occupancy to find duplicates
    for day in WEEKDAYS:
        day_list = occupancy[day]
        col = WEEKDAYS.index(day) + 2
        for i, cell in enumerate(day_list):
            row = i + 2
            if cell is None:
                # ensure cell has border
                c = ws.cell(row=row, column=col)
                c.border = border
            else:
                # already handled when writing course, ensure border and alignment
                c = ws.cell(row=row, column=col)
                c.alignment = align
                c.border = border

    # print conflicts
    if conflicts:
        seen = set()
        for day, slot_label, name, other_name in conflicts:
            key = (day, slot_label, name, other_name)
            if key in seen:
                continue
            seen.add(key)
            print(f"衝突: {day} {slot_label} -> {name} 與 {other_name} 時間重疊")

    # styling: set column widths
    ws.column_dimensions[get_column_letter(1)].width = 14
    for i in range(2, 2 + len(WEEKDAYS)):
        ws.column_dimensions[get_column_letter(i)].width = 28

    # set row heights
    for r in range(2, 2 + len(slots)):
        ws.row_dimensions[r].height = 30

    wb.save(filename)
    print(f"已輸出 {filename}")


if __name__ == '__main__':
    try:
        create_timetable(COURSES)
    except ModuleNotFoundError:
        print("請先安裝 openpyxl：pip install openpyxl")

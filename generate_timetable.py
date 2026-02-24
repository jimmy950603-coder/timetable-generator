from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill, Font
from openpyxl.utils import get_column_letter
from datetime import datetime, time, timedelta


def to_minutes(tstr):
    # tstr like '08:00'
    h, m = map(int, tstr.split(':'))
    return h * 60 + m


def minutes_to_label(m):
    h = m // 60
    mm = m % 60
    return f"{h:02d}:{mm:02d}"


def make_timeslots(start_hour=8, end_hour=18):
    # produce slot start minutes for each 1-hour slot: 08:00~09:00 ...
    slots = []
    for h in range(start_hour, end_hour):
        s = h * 60
        e = s + 60
        slots.append((s, e))
    return slots


def main():
    # course data
    courses = [
        ("電子實習", "邱聰輝", "週一", "08:00", "10:50"),
        ("嵌入式系統實務", "王得貴", "週一", "11:00", "11:50"),
        ("嵌入式系統實務", "王得貴", "週一", "13:00", "14:50"),
        ("體育(四)桌球", "陳建彰", "週一", "15:00", "16:50"),
        ("微處理機應用實務", "羅慶權", "週二", "11:00", "11:50"),
        ("雲端化無線存取網路實務", "劉恩成", "週二", "13:00", "15:50"),
        ("人工智慧概論", "賴文政", "週三", "08:00", "09:00"),
        ("工程數學(二)", "郭慶祥", "週三", "09:00", "10:50"),
        ("專題製作(一)", "潘晉發", "週三", "15:00", "16:50"),
        ("英語聽講(初級)", "吳秉潔", "週四", "08:00", "09:50"),
        ("微處理機應用實務", "羅慶權", "週四", "10:00", "11:50"),
        ("自動控制與實習", "謝飛虎", "週四", "13:00", "16:50"),
        ("科技英文閱讀與寫作訓練(四)", "簡珮玲", "週四", "17:00", "17:50"),
        ("工程數學(二)", "郭慶祥", "週五", "08:00", "08:50"),
        ("人工智慧概論", "賴文政", "週五", "09:00", "10:50"),
    ]

    weekdays = ["週一", "週二", "週三", "週四", "週五"]

    # timeslots covering 08:00~18:00 (one-hour blocks)
    slots = make_timeslots(8, 18)

    # mapping day->list of slot lists (each slot contains list of course indices)
    grid = {d: [ [] for _ in slots] for d in weekdays}

    # compute for each course which slot indices it occupies
    course_slots = []
    for idx, (name, teacher, day, start, end) in enumerate(courses):
        smin = to_minutes(start)
        emin = to_minutes(end)
        indices = []
        for i, (ss, ee) in enumerate(slots):
            # overlap if slot_start < end and slot_end > start
            if ss < emin and ee > smin:
                indices.append(i)
                grid[day][i].append(idx)
        course_slots.append(indices)

    # detect conflicts
    conflicts = []
    for day in weekdays:
        for i, cell in enumerate(grid[day]):
            if len(cell) > 1:
                tlabel = f"{minutes_to_label(slots[i][0])}~{minutes_to_label(slots[i][1])}"
                names = [courses[c][0] for c in cell]
                conflicts.append((day, tlabel, names))

    if conflicts:
        for day, tlabel, names in conflicts:
            print(f"衝突：{day} {tlabel} -> {', '.join(names)}")

    # build workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # header
    ws.cell(row=1, column=1, value="時間")
    for j, d in enumerate(weekdays, start=2):
        ws.cell(row=1, column=j, value=d)

    # write time labels
    for i, (ss, ee) in enumerate(slots, start=2):
        label = f"{minutes_to_label(ss)}~{minutes_to_label(ee)}"
        ws.cell(row=i, column=1, value=label)

    # styles
    align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin = Side(border_style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    red_fill = PatternFill(start_color='FF9999', end_color='FF9999', fill_type='solid')

    # prepare written flag to avoid duplicating merges
    written = {d: [False]*len(slots) for d in weekdays}

    # write cells by course to enable merging when possible
    for idx, (name, teacher, day, start, end) in enumerate(courses):
        indices = course_slots[idx]
        if not indices:
            continue
        col = weekdays.index(day) + 2

        # check if all the slots for this course are exclusively occupied by this course
        exclusive = all(len(grid[day][i]) == 1 for i in indices)

        if exclusive and len(indices) > 1:
            top = indices[0] + 2
            bottom = indices[-1] + 2
            ws.merge_cells(start_row=top, start_column=col, end_row=bottom, end_column=col)
            cell = ws.cell(row=top, column=col)
            cell.value = f"{name}\n{teacher}教授"
            cell.alignment = align
            cell.border = border
            # apply border/fill/alignment to merged area cells
            for r in range(top, bottom+1):
                ccell = ws.cell(row=r, column=col)
                ccell.alignment = align
                ccell.border = border
            # mark written
            for i in indices:
                written[day][i] = True
        else:
            # write per-slot; if any slot has multiple courses -> mark red
            for i in indices:
                if written[day][i]:
                    continue
                r = i + 2
                cell = ws.cell(row=r, column=col)
                cell_course_ids = grid[day][i]
                if len(cell_course_ids) == 1:
                    cid = cell_course_ids[0]
                    cname, cteacher, _, _, _ = courses[cid]
                    cell.value = f"{cname}\n{cteacher}教授"
                else:
                    # conflict: join names and teachers but keep two lines
                    names_line = ' / '.join([courses[cid][0] for cid in cell_course_ids])
                    teachers_line = ' / '.join([courses[cid][1] for cid in cell_course_ids])
                    cell.value = f"{names_line}\n{teachers_line}教授"
                    cell.fill = red_fill
                cell.alignment = align
                cell.border = border
                written[day][i] = True

    # fill empty cells with borders and alignment
    for i in range(len(slots)):
        r = i + 2
        for j, day in enumerate(weekdays, start=2):
            cday = weekdays[j-2]
            if not written[cday][i]:
                cell = ws.cell(row=r, column=j)
                cell.value = ""
                cell.alignment = align
                cell.border = border

    # set column widths
    ws.column_dimensions[get_column_letter(1)].width = 16
    for j in range(2, 7):
        ws.column_dimensions[get_column_letter(j)].width = 22

    # set row heights a bit
    for i in range(2, 2 + len(slots)):
        ws.row_dimensions[i].height = 30

    # save
    out = 'timetable.xlsx'
    wb.save(out)
    print(f"已輸出 {out}")


if __name__ == '__main__':
    main()

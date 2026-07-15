import os
from dataclasses import dataclass
from typing import Dict, List, Optional, Sequence, Set, Tuple

import openpyxl
from openpyxl.styles import PatternFill


GREEN_FILL = PatternFill(start_color="CCFFCC", end_color="CCFFCC", fill_type="solid")


@dataclass(frozen=True)
class TabData:
    tab_name: str
    numbers: List[str]


def _list_excel_files(input_dir: str) -> List[str]:
    """List excel files from input_dir.

    Uses glob so extension matching is case-insensitive and works reliably
    even if file names are not returned consistently by filesystem tools.
    """
    import glob

    if not os.path.isdir(input_dir):
        return []

    patterns = [
        os.path.join(input_dir, "*.xlsx"),
        os.path.join(input_dir, "*.XLSX"),
        os.path.join(input_dir, "*.xlsm"),
        os.path.join(input_dir, "*.XLSM"),
        os.path.join(input_dir, "*.xls"),
        os.path.join(input_dir, "*.XLS"),
    ]

    files: List[str] = []
    for pattern in patterns:
        files.extend(glob.glob(pattern))

    # de-dup and filter Excel temp / lock files
    deduped = []
    seen = set()
    for p in sorted(set(files)):
        name = os.path.basename(p)
        if name.startswith(".~") or ".~lock" in name:
            continue
        if "#" in name:
            continue
        if p in seen:
            continue
        seen.add(p)
        deduped.append(p)

    return deduped



def _iter_relevant_tabs(wb: openpyxl.Workbook) -> Sequence[str]:
    # only tabs whose names start with "КС2"
    return [ws.title for ws in wb.worksheets if ws.title.startswith("КС2")]


def _extract_numbers_from_tab(ws: openpyxl.worksheet.worksheet.Worksheet) -> List[str]:
    """Extract position numbers from column B for a single worksheet.

    Start trigger: first row containing substring "позиции по смете".
    End trigger: first row containing substring "Итого прямые затраты по акту в текущих ценах".

    Per БР-5: the row with "позиции по смете" is a header row and must be skipped.
    Therefore, real data starts strictly from the next row (start_row + 1).
    """

    start_row: Optional[int] = None
    end_row: Optional[int] = None

    for row in ws.iter_rows(values_only=False):
        row_idx = row[0].row
        for cell in row:
            val = cell.value
            if isinstance(val, str):
                if start_row is None and "позиции по смете" in val:
                    start_row = row_idx
                if "Итого прямые затраты по акту в текущих ценах" in val:
                    end_row = row_idx
                    break
        if start_row is not None and end_row is not None:
            break

    if start_row is None or end_row is None:
        return []

    data_start = start_row + 1  # skip the technical header row ("2")
    if end_row < data_start:
        return []

    numbers: List[str] = []
    for r in range(data_start, end_row + 1):
        v = ws.cell(row=r, column=2).value  # column B
        if v is None:
            continue
        s = str(v).strip()
        if s == "":
            continue
        # БР-5: исключить техническую цифру "2" из строки шапки.
        # По ТЗ это означает, что позиционные данные начинаются строго
        # со строки после триггера "позиции по смете" (data_start = start_row + 1),
        # но на практике иногда "2" может попадать в данные (неоднородная вёрстка).
        # Если встречаем отдельную "2" как номер — пропускаем.
        if s == "2":
            continue
        numbers.append(s)
    return numbers




def _safe_sheet_name(name: str) -> str:
    # Excel sheet name constraints
    bad_chars = [":", "\\", "/", "?", "*", "[", "]"]
    for ch in bad_chars:
        name = name.replace(ch, "_")
    name = name.strip()
    return name[:31] if len(name) > 31 else name


def process_all_excel(input_dir: str = "data/input", output_dir: str = "data/output") -> str:
    os.makedirs(output_dir, exist_ok=True)

    out_path = os.path.join(output_dir, "Сводный_анализ_актов.xlsx")

    from openpyxl import Workbook

    out_wb = Workbook()
    # remove default sheet
    if out_wb.worksheets:
        default_ws = out_wb.worksheets[0]
        out_wb.remove(default_ws)

    files = _list_excel_files(input_dir)
    for file_path in files:
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
        except Exception as e:
            # Файл может быть повреждён/заблокирован Excel'ем — пропускаем
            # и продолжаем обработку остальных.
            print(f"Предупреждение: не удалось открыть файл '{file_path}': {e}")
            continue


        tab_names = list(_iter_relevant_tabs(wb))
        tab_names.sort()

        # Build tab data in order of appearance in workbook (we sorted by title;
        # requirement uses вкладка 1/2/3, so we rely on sorted titles for stable mapping)
        extracted: List[TabData] = []
        for t in tab_names:
            ws = wb[t]
            nums = _extract_numbers_from_tab(ws)
            extracted.append(TabData(tab_name=t, numbers=nums))

        # Prepare per-file result sheet
        file_base = os.path.basename(file_path)
        sheet_name = _safe_sheet_name(os.path.splitext(file_base)[0])
        out_ws = out_wb.create_sheet(sheet_name)

        # Column 1: unique sorted numbers from all tabs of this file
        all_numbers_set: Set[str] = set()
        for td in extracted:
            all_numbers_set.update(td.numbers)
        def _sort_key(val: str):
            s = str(val).strip()
            if s.isdigit():
                return (0, int(s), "")
            return (1, 0, s)

        all_sorted = sorted(all_numbers_set, key=_sort_key)


        out_ws.cell(row=1, column=1, value="Общие номера")
        out_ws.cell(row=1, column=2, value="Вкладка 1")
        out_ws.cell(row=1, column=3, value="Вкладка 2")
        out_ws.cell(row=1, column=4, value="Вкладка 3")

        # columns 2-4 are per вкладка 1/2/3. If missing, leave blank.
        tab1 = extracted[0].numbers if len(extracted) >= 1 else []
        tab2 = extracted[1].numbers if len(extracted) >= 2 else []
        tab3 = extracted[2].numbers if len(extracted) >= 3 else []

        # Write column 1 values
        for i, num in enumerate(all_sorted, start=2):
            out_ws.cell(row=i, column=1, value=num)

        # For columns 2-4: fill rows corresponding to Общий столбец values.
        def write_tab_col(tab_nums: List[str], col_idx: int) -> None:
            tab_set = set(tab_nums)
            for r in range(2, 2 + len(all_sorted)):
                v = out_ws.cell(row=r, column=1).value
                if v is None:
                    continue
                cell = out_ws.cell(row=r, column=col_idx)
                if str(v).strip() in tab_set:
                    cell.value = v
                    # Per requirement: highlight cell of tab column when number exists in Общий column.
                    # (do NOT color column 1)
                    cell.fill = GREEN_FILL

        write_tab_col(tab1, 2)
        write_tab_col(tab2, 3)
        write_tab_col(tab3, 4)

    out_wb.save(out_path)
    return out_path


if __name__ == "__main__":
    path = process_all_excel()
    print(path)


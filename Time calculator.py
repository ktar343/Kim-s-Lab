from __future__ import annotations

import os
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.utils import get_column_letter


def parse_time_hms(t: str) -> datetime:
    """'HH:MM:SS' -> 오늘 날짜의 datetime으로 변환(시간 계산용)"""
    t = t.strip()
    hh, mm, ss = map(int, t.split(":"))
    now = datetime.now()
    return now.replace(hour=hh, minute=mm, second=ss, microsecond=0)


def generate_times(start_dt: datetime, interval_sec: int = 15, count: int = 120) -> list[str]:
    """start_dt부터 interval_sec 간격으로 count개, 'HH:MM:SS' 문자열 리스트"""
    return [(start_dt + timedelta(seconds=interval_sec * i)).strftime("%H:%M:%S") for i in range(count)]


def main():
    print("=== 15초 간격 시간 120개 엑셀 생성기 (시간만 저장) ===")

    # 1) 몇 개 만들 건지
    while True:
        try:
            n = int(input("초기 데이터(시작 시간) 개수 입력 (예: 1, 3, 4): ").strip())
            if n <= 0:
                raise ValueError
            break
        except Exception:
            print("양의 정수를 입력해 주세요.")

    entries: list[tuple[str, datetime, int]] = []  # (T이름, 시작dt, 열번호)

    # 2) 각 시작시간과 넣을 열 번호 입력
    for i in range(1, n + 1):
        while True:
            try:
                t_str = input(f"[{i}/{n}] 시작 시간 입력 (HH:MM:SS): ").strip()
                start_dt = parse_time_hms(t_str)
                break
            except Exception:
                print("시간 형식이 올바르지 않습니다. 예: 12:31:31")

        while True:
            try:
                col_idx = int(input(f"    결과를 넣을 엑셀 '열 번호' 입력 (1=A, 3=C 등): ").strip())
                if col_idx <= 0:
                    raise ValueError
                break
            except Exception:
                print("열 번호는 1 이상의 정수로 입력해 주세요. (예: 1, 3, 5 ...)")

        entries.append((f"T{i}", start_dt, col_idx))

    # 3) 엑셀 생성
    wb = Workbook()
    ws = wb.active
    ws.title = "times"

    meta = wb.create_sheet("meta")
    meta["A1"] = "Series"
    meta["B1"] = "StartTime(HH:MM:SS)"
    meta["C1"] = "ExcelColumn"

    # 4) times 시트에는 '시간값만' 넣기 (row=1부터 120개)
    for row_meta, (name, start_dt, col_idx) in enumerate(entries, start=2):
        times = generate_times(start_dt, interval_sec=15, count=120)

        # 시간만 채우기
        for r, v in enumerate(times, start=1):
            ws.cell(row=r, column=col_idx, value=v)

        # meta 시트에만 정보 기록
        meta[f"A{row_meta}"] = name
        meta[f"B{row_meta}"] = start_dt.strftime("%H:%M:%S")
        meta[f"C{row_meta}"] = f"{col_idx} ({get_column_letter(col_idx)})"

        # 열 너비
        ws.column_dimensions[get_column_letter(col_idx)].width = 12

    # 5) 저장: .py 파일 있는 폴더
    script_dir = os.path.dirname(os.path.abspath(__file__))
    filename = f"time_only_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    save_path = os.path.join(script_dir, filename)

    wb.save(save_path)
    print("\n완료!")
    print(f"저장 파일: {save_path}")
    print("times 시트에는 시간만 들어있습니다. (헤더/문자 없음)")


if __name__ == "__main__":
    main()

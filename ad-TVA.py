import os
import random
from datetime import datetime, timedelta
from openpyxl import Workbook

MONTH_MAP = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "May", 6: "Jun",
    7: "Jul", 8: "Aug", 9: "Sep", 10: "Oct", 11: "Nov", 12: "Dec"
}

def parse_date_input(s: str) -> datetime.date:
    s = s.strip().lower()
    if s == "today":
        return datetime.now().date()
    try:
        return datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        raise ValueError("DATE 입력은 'today' 또는 'YYYY-MM-DD' 형식이어야 합니다. 예) today / 2026-02-01")

def parse_time_input(s: str) -> datetime.time:
    s = s.strip()
    try:
        return datetime.strptime(s, "%H:%M:%S").time()
    except ValueError:
        raise ValueError("TIME 입력은 'HH:MM:SS' 형식이어야 합니다. 예) 10:04:55")

def clamp(x, lo, hi):
    return max(lo, min(hi, x))

def ease_in_out(t: float) -> float:
    """
    0~1 구간에서 부드럽게(가속->감속) 변하는 easing.
    t=0 -> 0, t=1 -> 1
    """
    t = clamp(t, 0.0, 1.0)
    return t * t * (3 - 2 * t)  # smoothstep

def gen_fid_c_series(
    n_points: int,
    avg: float,
    amp: float,
    plateau_min_min: int = 4,
    plateau_max_min: int = 7,
    ramp_min_min: int = 5,
    ramp_max_min: int = 10,
    noise_std: float = 0.05,
    max_step_per_15s: float = 0.20
):
    """
    측정 신뢰성 있는 FID C 시계열 생성:
    - 4~7분 plateau(거의 일정)
    - ramp up(완만 상승)
    - top plateau(짧게 유지)
    - ramp down(완만 하강)
    - 남는 구간은 다음 사이클로 이어짐

    amp: 평균에서 위로 올라가는 최대 상승 폭(예: 3이면 avg~avg+3 정도)
    noise_std: 작은 측정 노이즈 표준편차
    max_step_per_15s: 15초 간격에서 최대 변화량 제한(튀는 값 방지)
    """

    def min_to_pts(m):  # 분 -> 포인트(15초 간격: 1분=4포인트)
        return int(round(m * 4))

    series = []
    i = 0
    base = avg  # 기준선

    while i < n_points:
        # 구간 길이(분 단위) 랜덤 -> 포인트로 변환
        plateau_pts = min_to_pts(random.randint(plateau_min_min, plateau_max_min))  # 4~7분
        ramp_up_pts = min_to_pts(random.randint(ramp_min_min, ramp_max_min))       # 5~10분
        top_hold_pts = min_to_pts(random.randint(1, 3))                            # 1~3분 유지(선택)
        ramp_dn_pts = min_to_pts(random.randint(ramp_min_min, ramp_max_min))       # 5~10분

        # 이번 사이클 목표 정점 (avg + amp 범위 안에서 랜덤)
        peak = base + random.uniform(0.6 * amp, 1.0 * amp)

        # 1) plateau: 거의 일정 (작은 노이즈만)
        for _ in range(plateau_pts):
            if i >= n_points: break
            target = base
            series.append(target)
            i += 1

        # 2) ramp up: base -> peak (easing으로 부드럽게)
        for k in range(ramp_up_pts):
            if i >= n_points: break
            t = (k + 1) / ramp_up_pts
            target = base + (peak - base) * ease_in_out(t)
            series.append(target)
            i += 1

        # 3) top hold: peak 부근 유지
        for _ in range(top_hold_pts):
            if i >= n_points: break
            series.append(peak)
            i += 1

        # 4) ramp down: peak -> base (easing)
        for k in range(ramp_dn_pts):
            if i >= n_points: break
            t = (k + 1) / ramp_dn_pts
            target = peak + (base - peak) * ease_in_out(t)
            series.append(target)
            i += 1

        # 다음 사이클을 위해 base를 아주 조금만 드리프트(현실감)
        base = base + random.uniform(-0.1, 0.1)

    # 노이즈 추가 + 변화량 제한(슬루레이트 제한) + 소수 둘째자리
    out = []
    prev = series[0]
    for x in series:
        noisy = x + random.gauss(0, noise_std)

        # 15초 간격에서 튀는 값 방지: 이전값 대비 최대 변화량 제한
        delta = noisy - prev
        delta = clamp(delta, -max_step_per_15s, max_step_per_15s)
        smooth = prev + delta

        out.append(round(smooth, 2))
        prev = smooth

    return out

def main():
    script_dir = os.path.dirname(os.path.abspath(__file__))

    d = parse_date_input(input("DATE 입력 (today 또는 YYYY-MM-DD): "))
    t0 = parse_time_input(input("시작 TIME 입력 (HH:MM:SS): "))
    avg_fid_c = float(input("FID C 평균값 입력 (예: 8.34): ").strip())

    # 상승폭(평균에서 얼마나 올라갈지) - 기존 '변동폭' 대신 더 현실적인 파라미터
    amp_in = input("FID C 최대 상승폭(평균 기준, 예: 3.0) [기본 3.0]: ").strip()
    amp = float(amp_in) if amp_in else 3.0

    # 노이즈 크기
    noise_in = input("FID C 노이즈(표준편차, 예: 0.05) [기본 0.05]: ").strip()
    noise_std = float(noise_in) if noise_in else 0.05

    out_name = input("저장 파일명 입력 (예: 02501 또는 02501.xlsx): ").strip()
    if not out_name:
        raise ValueError("파일명은 반드시 입력해야 합니다.")
    if not out_name.lower().endswith(".xlsx"):
        out_name += ".xlsx"
    out_path = os.path.join(script_dir, out_name)

    wb = Workbook()
    ws = wb.active
    ws.title = "data"

    # Row 2 헤더(사용자 코드 기준)
    ws.cell(row=2, column=2, value="DATE")
    ws.cell(row=2, column=4, value="TIME")
    ws.cell(row=2, column=5, value="FID B")
    ws.cell(row=2, column=6, value="ACKG")
    ws.cell(row=2, column=7, value="ROUND")
    ws.cell(row=2, column=8, value="FID C")
    ws.cell(row=2, column=9, value="ONCE")
    ws.cell(row=2, column=10, value="NTRACTION")

    # Row 3: --- (A~J)
    for col in range(1, 11):
        ws.cell(row=3, column=col, value="---")

    # 시간축 120개 생성
    start_dt = datetime.combine(d, t0)

    # ✅ 개선된 FID C 시계열(120개) 생성
    fidc_series = gen_fid_c_series(
        n_points=120,
        avg=avg_fid_c,
        amp=amp,
        noise_std=noise_std,
        plateau_min_min=4,
        plateau_max_min=7,
        ramp_min_min=5,
        ramp_max_min=10,
        max_step_per_15s=0.20
    )

    for i in range(120):
        cur_dt = start_dt + timedelta(seconds=15 * i)

        day_val = cur_dt.day
        mon_val = MONTH_MAP[cur_dt.month]
        yy_val = cur_dt.year % 100
        time_val = cur_dt.time()

        fid_b = 0
        ackg = "PPM"
        round_ok = "OK"
        fid_c = fidc_series[i]
        once = "PPM"
        ntration = "OK"

        r = 4 + i
        ws.cell(row=r, column=1, value=day_val)
        ws.cell(row=r, column=2, value=mon_val)
        ws.cell(row=r, column=3, value=yy_val)
        ws.cell(row=r, column=4, value=time_val)
        ws.cell(row=r, column=4).number_format = "hh:mm:ss"

        ws.cell(row=r, column=5, value=fid_b)
        ws.cell(row=r, column=6, value=ackg)
        ws.cell(row=r, column=7, value=round_ok)
        ws.cell(row=r, column=8, value=fid_c)
        ws.cell(row=r, column=9, value=once)
        ws.cell(row=r, column=10, value=ntration)

    wb.save(out_path)
    print(f"\n완료! 생성된 엑셀 파일: {out_path}")

if __name__ == "__main__":
    main()

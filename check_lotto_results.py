"""
check_lotto_results.py
─────────────────────────────────────────────
recommended_lotto_all_25.txt (및 history/ 백업 파일)에 저장된 5개 그룹 25세트 추천번호와
lotto_data.xlsx의 실제 당첨번호를 비교하여 등수(1~5등)를 판정하고,
결과를 lotto_data.xlsx에 누적 기록 및 그룹별 당첨 통계를 생성합니다.
"""

import glob
import os
import re
import shutil
import sys
import pandas as pd
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

from lotto_excel_utils import (
    auto_fit_sheet_columns,
    format_draw_date,
    save_main_sheet_preserving_others,
)

# Windows 콘솔 인코딩 대응
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass

EXCEL_FILE = "lotto_data.xlsx"
ALL_25_FILE = "recommended_lotto_all_25.txt"
HISTORY_DIR = "history"

# (파일 내 그룹 헤더명, 요약 표시용 짧은 이름, Sheet1 컬럼명)
GROUP_META = [
    ("그룹 1 (LSTM)", "LSTM", "그룹1_LSTM"),
    ("그룹 2 (LSTM - 그룹1 제외)", "LSTM - 그룹1 제외", "그룹2_LSTM제외"),
    ("그룹 3 (XGBoost & LightGBM)", "XGBoost & LightGBM", "그룹3_XGB_LGB"),
    ("그룹 4 (XGBoost - 그룹3 제외)", "XGBoost - 그룹3 제외", "그룹4_XGB제외"),
    ("그룹 5 (Random Forest)", "Random Forest", "그룹5_RF"),
]

RANK_WEIGHTS = {1: 100000, 2: 10000, 3: 1000, 4: 50, 5: 5}


def normalize_group_name(raw_name: str) -> str:
    """파일에서 읽은 그룹명을 표준 그룹명으로 매칭합니다."""
    cleaned = raw_name.strip()
    for std_name, _, _ in GROUP_META:
        if cleaned == std_name:
            return std_name
    for idx, (std_name, _, _) in enumerate(GROUP_META, start=1):
        if cleaned.startswith(f"그룹 {idx}") or cleaned.startswith(f"그룹{idx}"):
            return std_name
    return cleaned


def parse_recommendation_file(file_path: str) -> tuple[int | None, dict[str, list[tuple[int, list[int]]]]]:
    """
    recommended_lotto_all_25.txt 형식의 파일에서 회차와 5개 그룹별 추천 세트를 파싱합니다.
    반환: (round_no, {그룹명: [(세트번호, [6개 번호]), ...]})
    """
    round_no = None
    groups: dict[str, list[tuple[int, list[int]]]] = {}
    current_group = None

    with open(file_path, "r", encoding="utf-8") as f:
        for line in f:
            line_stripped = line.strip()
            if not line_stripped:
                continue

            if round_no is None:
                m_round = re.search(r"로또\s*(\d+)\s*회차", line_stripped)
                if m_round:
                    round_no = int(m_round.group(1))
                    continue

            m_grp = re.match(r"^\[\s*(그룹\s*\d+[^]]*)\s*\]$", line_stripped)
            if m_grp:
                current_group = normalize_group_name(m_grp.group(1))
                groups.setdefault(current_group, [])
                continue

            m_set = re.search(r"세트\s*(\d+)\s*:\s*\[([^\]]+)\]", line_stripped)
            if m_set and current_group is not None:
                set_no = int(m_set.group(1))
                nums = [int(x.strip()) for x in m_set.group(2).split(",") if x.strip()]
                if len(nums) == 6:
                    groups[current_group].append((set_no, sorted(nums)))

    return round_no, groups


def sync_current_recommendation_to_history(evaluated_rounds: set[int]) -> None:
    """
    현재 recommended_lotto_all_25.txt가 덮어쓰이기 전에 history/ 폴더로 안전하게 백업합니다.
    """
    if not os.path.exists(ALL_25_FILE):
        return

    round_no, groups = parse_recommendation_file(ALL_25_FILE)
    if round_no is None or not groups:
        return

    os.makedirs(HISTORY_DIR, exist_ok=True)
    history_path = os.path.join(HISTORY_DIR, f"recommended_{round_no}_all_25.txt")

    # 아직 당첨 번호가 나오지 않은 회차라면 최신 파일로 덮어쓰고,
    # 이미 추첨된 회차는 백업이 없을 때만 복사합니다.
    if not os.path.exists(history_path) or round_no not in evaluated_rounds:
        shutil.copy2(ALL_25_FILE, history_path)


def load_all_recommendations() -> dict[int, dict[str, list[tuple[int, list[int]]]]]:
    """history/ 및 현재 파일에서 모든 회차별 추천 번호를 불러옵니다."""
    all_recs: dict[int, dict[str, list[tuple[int, list[int]]]]] = {}

    if os.path.isdir(HISTORY_DIR):
        for path in sorted(glob.glob(os.path.join(HISTORY_DIR, "recommended_*_all_25.txt"))):
            r_no, grps = parse_recommendation_file(path)
            if r_no is not None and grps:
                all_recs[r_no] = grps

    if os.path.exists(ALL_25_FILE):
        r_no, grps = parse_recommendation_file(ALL_25_FILE)
        if r_no is not None and grps and r_no not in all_recs:
            all_recs[r_no] = grps

    return all_recs


def judge_lotto_rank(
    pred_nums: list[int], win_nums: set[int], bonus_num: int | None
) -> tuple[list[int], bool, int | None]:
    """
    예측 번호 6개와 실제 당첨번호 6개 + 보너스를 비교하여 등수를 판정합니다.
    반환: (일치번호 리스트, 보너스일치 여부, 등수(1~5 또는 None))
    """
    matched = sorted(set(pred_nums) & win_nums)
    cnt = len(matched)
    bonus_hit = (bonus_num is not None) and (bonus_num in pred_nums)

    if cnt == 6:
        rank = 1
    elif cnt == 5 and bonus_hit:
        rank = 2
    elif cnt == 5:
        rank = 3
    elif cnt == 4:
        rank = 4
    elif cnt == 3:
        rank = 5
    else:
        rank = None

    return matched, bonus_hit, rank


def format_group_cell(rank_counts: dict[int, int], max_match: int) -> str:
    """그룹별 회차 결과 셀 문구를 생성합니다."""
    hits = [f"{r}등({rank_counts[r]}건)" for r in range(1, 6) if rank_counts[r] > 0]
    if hits:
        return ", ".join(hits)
    return f"낙첨 (최다 {max_match}개)"


def write_summary_and_detail_sheets(
    file_path: str,
    stats_rows: list[list],
    detail_rows: list[list],
    evaluated_round_count: int,
):
    """
    lotto_data.xlsx에 '그룹별_당첨통계' 및 '추천번호_상세기록' 시트를 생성/갱신합니다.
    """
    wb = openpyxl.load_workbook(file_path)

    header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    win_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    top_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    header_font = Font(bold=True)
    bold_font = Font(bold=True)

    # ── 1) 그룹별_당첨통계 시트 ──
    stat_sheet_name = "그룹별_당첨통계"
    if stat_sheet_name in wb.sheetnames:
        del wb[stat_sheet_name]
    ws_stat = wb.create_sheet(title=stat_sheet_name)

    stat_headers = [
        "순위", "그룹명", "누적평가회차", "총게임수",
        "1등", "2등", "3등", "4등", "5등",
        "총당첨건수", "당첨률(%)", "평균일치개수", "최고등수", "추천비고",
    ]
    ws_stat.append(stat_headers)
    for c_idx in range(1, len(stat_headers) + 1):
        cell = ws_stat.cell(1, c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(stats_rows, start=2):
        ws_stat.append(row)
        is_top = (r_idx == 2 and evaluated_round_count > 0)
        for c_idx in range(1, len(stat_headers) + 1):
            cell = ws_stat.cell(r_idx, c_idx)
            if is_top:
                cell.fill = top_fill
                cell.font = bold_font
            cell.alignment = Alignment(
                horizontal="left" if c_idx in (2, 14) else "center",
                vertical="center",
            )

    ws_stat.append([])
    note = (
        "※ 당첨 기준: 1등(6개), 2등(5개+보너스), 3등(5개), 4등(4개), 5등(3개) | "
        "매주 결과가 누적될수록 1위 그룹을 주력 추천 그룹으로 활용하세요."
    )
    ws_stat.append([note])
    ws_stat.cell(ws_stat.max_row, 1).font = Font(italic=True, color="595959")
    auto_fit_sheet_columns(ws_stat, min_width=10, max_width=40)

    # ── 2) 추천번호_상세기록 시트 ──
    detail_sheet_name = "추천번호_상세기록"
    if detail_sheet_name in wb.sheetnames:
        del wb[detail_sheet_name]
    ws_det = wb.create_sheet(title=detail_sheet_name)

    detail_headers = [
        "회차", "추첨일", "당첨번호", "보너스",
        "그룹명", "세트", "추천번호", "일치번호", "일치개수", "보너스일치", "당첨결과",
    ]
    ws_det.append(detail_headers)
    for c_idx in range(1, len(detail_headers) + 1):
        cell = ws_det.cell(1, c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for r_idx, row in enumerate(detail_rows, start=2):
        ws_det.append(row)
        result_text = str(row[-1])
        is_winner = result_text != "낙첨"
        for c_idx in range(1, len(detail_headers) + 1):
            cell = ws_det.cell(r_idx, c_idx)
            if is_winner:
                cell.fill = win_fill
                if c_idx == len(detail_headers):
                    cell.font = bold_font
            cell.alignment = Alignment(
                horizontal="left" if c_idx in (3, 5, 7, 8) else "center",
                vertical="center",
            )

    auto_fit_sheet_columns(ws_det, min_width=10, max_width=36)

    wb.active = 0
    try:
        wb.save(file_path)
    except PermissionError:
        print()
        print("=" * 50)
        print("[오류] 파일 저장 실패!")
        print(f"  '{file_path}' 파일이 현재 Excel에서 열려 있습니다.")
        print("  Excel을 닫은 후 다시 실행해 주세요.")
        print("=" * 50)
        sys.exit(1)


def main():
    print("=" * 55)
    print("  추천번호(5개 그룹) 당첨 결과 비교 및 엑셀 누적 기록")
    print("=" * 55)

    if not os.path.exists(EXCEL_FILE):
        print(f"[오류] '{EXCEL_FILE}' 파일이 없습니다.")
        sys.exit(1)

    df = pd.read_excel(EXCEL_FILE)
    first_col = df.columns[0]
    if first_col != "회차":
        df = df.rename(columns={first_col: "회차"})

    # 기존에 저장된 추천결과 컬럼이 없으면 생성
    result_cols = ["추천당첨결과"] + [col_name for _, _, col_name in GROUP_META]
    for col in result_cols:
        if col not in df.columns:
            df[col] = None
        df[col] = df[col].astype(object)

    # 엑셀에 실제 당첨번호가 존재하는 회차 집합 확인
    available_draws: dict[int, dict] = {}
    num_cols = ["번호1", "번호2", "번호3", "번호4", "번호5", "번호6"]
    for idx, row in df.iterrows():
        if pd.isna(row["회차"]):
            continue
        r_no = int(row["회차"])
        nums = [row[c] for c in num_cols]
        if all(pd.notna(n) for n in nums):
            bonus_val = int(row["보너스"]) if "보너스" in df.columns and pd.notna(row["보너스"]) else None
            draw_date_val = format_draw_date(row["추첨일"]) if "추첨일" in df.columns else None
            available_draws[r_no] = {
                "df_idx": idx,
                "win_nums": {int(n) for n in nums},
                "win_list": sorted(int(n) for n in nums),
                "bonus": bonus_val,
                "draw_date": draw_date_val or "",
            }

    # 현재 recommended_lotto_all_25.txt를 history/로 백업
    sync_current_recommendation_to_history(set(available_draws.keys()))

    # 모든 추천 파일 불러오기
    all_recs = load_all_recommendations()
    if not all_recs:
        print(f"[안내] '{ALL_25_FILE}' 또는 '{HISTORY_DIR}/'에 추천번호 파일이 없습니다.")
        save_main_sheet_preserving_others(df, EXCEL_FILE)
        return

    # 그룹별 누적 통계 초기화
    cum_stats = {
        std_name: {
            "rounds": 0,
            "games": 0,
            "ranks": {1: 0, 2: 0, 3: 0, 4: 0, 5: 0},
            "total_matches": 0,
            "best_rank": None,
        }
        for std_name, _, _ in GROUP_META
    }

    evaluated_rounds: list[int] = []
    pending_rounds: list[int] = []
    detail_rows: list[list] = []

    for r_no in sorted(all_recs.keys()):
        if r_no not in available_draws:
            pending_rounds.append(r_no)
            continue

        evaluated_rounds.append(r_no)
        draw_info = available_draws[r_no]
        df_idx = draw_info["df_idx"]
        win_nums = draw_info["win_nums"]
        bonus = draw_info["bonus"]

        groups = all_recs[r_no]
        round_win_summaries = []
        overall_max_match = 0

        for std_name, short_name, col_name in GROUP_META:
            sets = groups.get(std_name, [])
            if not sets:
                continue

            cum_stats[std_name]["rounds"] += 1
            rank_counts = {1: 0, 2: 0, 3: 0, 4: 0, 5: 0}
            group_max_match = 0

            for set_no, pred_nums in sets:
                matched, bonus_hit, rank = judge_lotto_rank(pred_nums, win_nums, bonus)
                match_cnt = len(matched)
                group_max_match = max(group_max_match, match_cnt)
                overall_max_match = max(overall_max_match, match_cnt)

                cum_stats[std_name]["games"] += 1
                cum_stats[std_name]["total_matches"] += match_cnt

                if rank is not None:
                    rank_counts[rank] += 1
                    cum_stats[std_name]["ranks"][rank] += 1
                    prev_best = cum_stats[std_name]["best_rank"]
                    if prev_best is None or rank < prev_best:
                        cum_stats[std_name]["best_rank"] = rank

                detail_rows.append([
                    r_no,
                    draw_info["draw_date"],
                    ", ".join(map(str, draw_info["win_list"])),
                    bonus if bonus is not None else "-",
                    std_name,
                    f"세트 {set_no:02d}",
                    ", ".join(map(str, pred_nums)),
                    ", ".join(map(str, matched)) if matched else "-",
                    match_cnt,
                    "O" if bonus_hit else "-",
                    f"{rank}등" if rank is not None else "낙첨",
                ])

            df.at[df_idx, col_name] = format_group_cell(rank_counts, group_max_match)

            hits_str = ", ".join(f"{r}등({rank_counts[r]})" for r in range(1, 6) if rank_counts[r] > 0)
            if hits_str:
                round_win_summaries.append(f"{short_name}: {hits_str}")

        if round_win_summaries:
            df.at[df_idx, "추천당첨결과"] = " | ".join(round_win_summaries)
        else:
            df.at[df_idx, "추천당첨결과"] = f"당첨없음 (최다 {overall_max_match}개 일치)"

    # 상세 기록은 최신 회차가 위로 오도록 정렬
    detail_rows.sort(key=lambda row: (-row[0], [g[0] for g in GROUP_META].index(row[4]), row[5]))

    # 그룹별 누적 통계 정렬 및 표 구성
    scored_groups = []
    for order_idx, (std_name, _, _) in enumerate(GROUP_META):
        st = cum_stats[std_name]
        total_wins = sum(st["ranks"].values())
        score = sum(st["ranks"][r] * RANK_WEIGHTS[r] for r in range(1, 6))
        avg_match = (st["total_matches"] / st["games"]) if st["games"] > 0 else 0.0
        win_rate = (total_wins / st["games"] * 100) if st["games"] > 0 else 0.0
        scored_groups.append((
            (-score, -total_wins, -avg_match, order_idx),
            std_name,
            st,
            total_wins,
            win_rate,
            avg_match,
        ))

    scored_groups.sort(key=lambda item: item[0])

    stats_rows = []
    for rank_idx, (_, std_name, st, total_wins, win_rate, avg_match) in enumerate(scored_groups, start=1):
        best_rank_str = f"{st['best_rank']}등" if st["best_rank"] is not None else "-"
        if not evaluated_rounds:
            remark = "당첨번호 대기중"
        elif rank_idx == 1:
            remark = "★ 현재 최고 성적 (주력 추천)"
        else:
            remark = "-"

        stats_rows.append([
            rank_idx,
            std_name,
            st["rounds"],
            st["games"],
            st["ranks"][1],
            st["ranks"][2],
            st["ranks"][3],
            st["ranks"][4],
            st["ranks"][5],
            total_wins,
            round(win_rate, 1),
            round(avg_match, 2),
            best_rank_str,
            remark,
        ])

    # Sheet1 저장 + 날짜/당첨금 서식 정리 + 통계/상세 시트 기록
    save_main_sheet_preserving_others(df, EXCEL_FILE)
    write_summary_and_detail_sheets(EXCEL_FILE, stats_rows, detail_rows, len(evaluated_rounds))

    # 콘솔 리포트 출력
    if evaluated_rounds:
        latest_eval = evaluated_rounds[-1]
        latest_row = df.loc[available_draws[latest_eval]["df_idx"]]
        print(f"\n[비교 완료] 누적 평가 회차: {evaluated_rounds} (총 {len(evaluated_rounds)}회)")
        print(f"  ▶ 최근 평가 회차 ({latest_eval}회) 결과:")
        print(f"     요약: {latest_row['추천당첨결과']}")
        for std_name, _, col_name in GROUP_META:
            print(f"     - {std_name:28s}: {latest_row[col_name]}")

        print("\n  ▶ 그룹별 누적 성적 순위:")
        for row in stats_rows:
            print(f"     {row[0]}위. {row[1]:28s} | 당첨 {row[9]}건 ({row[10]}%) | 평균 {row[11]}개 일치 | {row[13]}")
    else:
        print(f"\n[대기] 아직 당첨번호가 발표되지 않은 추천 회차: {pending_rounds}")
        print("  다음 주 당첨번호가 업데이트되면 자동으로 비교 결과가 엑셀에 누적됩니다.")

    if pending_rounds and evaluated_rounds:
        print(f"\n[참고] 당첨 발표 대기 중인 추천 회차: {pending_rounds}")

    print(f"\n[저장 완료] '{EXCEL_FILE}' 서식(추첨일/1등당첨금) 및 통계 시트가 업데이트되었습니다.")


if __name__ == "__main__":
    main()

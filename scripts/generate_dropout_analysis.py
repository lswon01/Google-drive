from __future__ import annotations

import csv
import json
import re
from pathlib import Path

from openpyxl import load_workbook


BASE = Path("data")
OUT = Path("outputs") / "foreign_student_dropout_analysis"


def ss(value):
    return "" if value is None else str(value).strip()


def num(value):
    if value is None or ss(value) == "":
        return 0.0
    try:
        return float(value)
    except Exception:
        return 0.0


def pct(numerator, denominator):
    return round(numerator / denominator * 100, 1) if denominator else None


def fmt(value, suffix=""):
    if value is None:
        return "-"
    if isinstance(value, float) and value.is_integer():
        return f"{int(value):,}{suffix}"
    if isinstance(value, (int, float)):
        return f"{value:,.1f}{suffix}"
    return str(value)


def md_table(headers, rows):
    lines = [
        "| " + " | ".join(headers) + " |",
        "| " + " | ".join(["---"] * len(headers)) + " |",
    ]
    for row in rows:
        lines.append("| " + " | ".join(str(cell).replace("\n", " ") for cell in row) + " |")
    return "\n".join(lines)


def write_csv(path, rows):
    if not rows:
        return
    fields = []
    for row in rows:
        for key in row:
            if key not in fields:
                fields.append(key)
    with path.open("w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.DictWriter(handle, fieldnames=fields, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)


def read_dropout_files():
    country_rows = []
    total_rows = []
    validations = []

    for path in sorted(BASE.glob("외국학생 중도탈락 현황 (대학)_*.xlsx")):
        file_year = int(re.search(r"_(\d{4})\.xlsx$", path.name).group(1))
        workbook = load_workbook(path, read_only=True, data_only=True)
        worksheet = workbook.worksheets[0]
        worksheet.reset_dimensions()
        rows = list(worksheet.iter_rows(values_only=True))

        total = rows[6]
        basis_year = int(num(rows[7][0])) if len(rows) > 7 and num(rows[7][0]) else file_year - 1
        total_record = {
            "source_file": path.name,
            "file_year": file_year,
            "basis_year": basis_year,
            "enrolled_total": num(total[3]),
            "enrolled_degree": num(total[4]),
            "enrolled_joint": num(total[5]),
            "enrolled_language_training": num(total[6]),
            "enrolled_exchange": num(total[7]),
            "enrolled_visiting": num(total[8]),
            "enrolled_other_training": num(total[9]),
            "dropout_total": num(total[10]),
            "dropout_degree": num(total[11]),
            "dropout_joint": num(total[12]),
            "dropout_language_training": num(total[13]),
            "dropout_exchange": num(total[14]),
            "dropout_visiting": num(total[15]),
            "dropout_other_training": num(total[16]),
            "source_dropout_rate": num(total[17]),
        }
        total_record["calc_dropout_rate"] = pct(
            total_record["dropout_total"], total_record["enrolled_total"]
        )
        total_record["degree_dropout_rate"] = pct(
            total_record["dropout_degree"], total_record["enrolled_degree"]
        )
        total_record["language_training_dropout_rate"] = pct(
            total_record["dropout_language_training"],
            total_record["enrolled_language_training"],
        )
        total_record["exchange_dropout_rate"] = pct(
            total_record["dropout_exchange"], total_record["enrolled_exchange"]
        )
        total_rows.append(total_record)

        current_year = basis_year
        school = ""
        file_country_rows = []
        for row_number, row in enumerate(rows[7:], start=8):
            if not any(ss(value) for value in row):
                continue
            if ss(row[0]):
                current_year = int(num(row[0]))
            if ss(row[1]):
                school = ss(row[1])

            record = {
                "source_file": path.name,
                "file_year": file_year,
                "basis_year": current_year,
                "row_number": row_number,
                "school": school,
                "country": ss(row[2]),
                "enrolled_total": num(row[3]),
                "enrolled_degree": num(row[4]),
                "enrolled_joint": num(row[5]),
                "enrolled_language_training": num(row[6]),
                "enrolled_exchange": num(row[7]),
                "enrolled_visiting": num(row[8]),
                "enrolled_other_training": num(row[9]),
                "dropout_total": num(row[10]),
                "dropout_degree": num(row[11]),
                "dropout_joint": num(row[12]),
                "dropout_language_training": num(row[13]),
                "dropout_exchange": num(row[14]),
                "dropout_visiting": num(row[15]),
                "dropout_other_training": num(row[16]),
                "source_dropout_rate": num(row[17]),
            }
            record["calc_dropout_rate"] = pct(record["dropout_total"], record["enrolled_total"])
            record["degree_dropout_rate"] = pct(record["dropout_degree"], record["enrolled_degree"])
            record["language_training_dropout_rate"] = pct(
                record["dropout_language_training"], record["enrolled_language_training"]
            )
            file_country_rows.append(record)

        country_rows.extend(file_country_rows)
        for column in [
            "enrolled_total",
            "dropout_total",
            "dropout_degree",
            "dropout_language_training",
        ]:
            country_sum = round(sum(row[column] for row in file_country_rows), 6)
            validations.append(
                {
                    "source_file": path.name,
                    "check": f"country_sum_matches_total:{column}",
                    "expected_total_row": total_record[column],
                    "actual_country_sum": country_sum,
                    "status": "PASS" if abs(country_sum - total_record[column]) < 1e-6 else "FAIL",
                }
            )
        validations.append(
            {
                "source_file": path.name,
                "check": "file_year_is_basis_year_plus_1",
                "expected_total_row": file_year,
                "actual_country_sum": basis_year + 1,
                "status": "PASS" if file_year == basis_year + 1 else "FAIL",
            }
        )
        validations.append(
            {
                "source_file": path.name,
                "check": "reported_rate_matches_recalculated_rate_rounded_1dp",
                "expected_total_row": total_record["source_dropout_rate"],
                "actual_country_sum": total_record["calc_dropout_rate"],
                "status": "PASS"
                if abs(total_record["source_dropout_rate"] - total_record["calc_dropout_rate"]) < 0.11
                else "FAIL",
            }
        )

    return total_rows, country_rows, validations


def read_status_files():
    status_country_rows = []
    status_totals = []

    for path in sorted(BASE.glob("외국학생 현황 (대학)_*.xlsx")):
        file_year = int(re.search(r"_(\d{4})\.xlsx$", path.name).group(1))
        workbook = load_workbook(path, read_only=True, data_only=True)
        worksheet = workbook.worksheets[0]
        worksheet.reset_dimensions()
        rows = list(worksheet.iter_rows(values_only=True))

        total = rows[8]
        status_totals.append(
            {
                "source_file": path.name,
                "basis_year": file_year,
                "foreign_students_total": num(total[3]),
                "degree_total": num(total[4]),
                "nondegree_total": num(total[11]),
                "language_training": num(total[12]),
                "exchange": num(total[13]),
                "language_met": num(total[16]),
                "language_met_rate": num(total[20]),
                "degree_dorm_in": num(total[22]),
                "nondegree_dorm_in": num(total[25]),
            }
        )

        current_year = file_year
        school = ""
        for row_number, row in enumerate(rows[9:], start=10):
            if not any(ss(value) for value in row):
                continue
            if ss(row[0]):
                current_year = int(num(row[0]))
            if ss(row[1]):
                school = ss(row[1])
            status_country_rows.append(
                {
                    "source_file": path.name,
                    "basis_year": current_year,
                    "row_number": row_number,
                    "school": school,
                    "country": ss(row[2]),
                    "foreign_students_total": num(row[3]),
                    "degree_total": num(row[4]),
                    "nondegree_total": num(row[11]),
                    "language_training": num(row[12]),
                    "exchange": num(row[13]),
                    "language_met": num(row[16]),
                    "language_met_rate": num(row[20]),
                    "degree_dorm_in": num(row[22]),
                    "nondegree_dorm_in": num(row[25]),
                }
            )

    return status_totals, status_country_rows


def build_risk_rows(drop_country):
    risk_rows = []
    priority_reasons = {
        "베트남": "3년 누적 중도탈락 27명으로 최대, 2023년 15명 급증 후 2024년 개선 유지 필요",
        "중국": "2024년 중도탈락 5명으로 최근 최대, 규모 대비 관리 필요",
        "몽골": "3년 누적 이탈률 9.9%, 2022-2023년 구조적 취약 가능성",
        "일본": "2024년 중도탈락 2명 신규 발생, 최근 증가 감시",
        "미얀마": "2023-2024년 연속 중도탈락 발생, 규모 증가 후 안정화 필요",
        "홍콩": "소수지만 2023-2024년 높은 이탈률, 비율 해석 주의",
    }

    for country in sorted({row["country"] for row in drop_country}):
        country_rows = [row for row in drop_country if row["country"] == country]

        def sum_year(column, year):
            return sum(row[column] for row in country_rows if row["basis_year"] == year)

        enrolled_3yr = sum(row["enrolled_total"] for row in country_rows)
        dropout_3yr = sum(row["dropout_total"] for row in country_rows)
        rate_3yr = pct(dropout_3yr, enrolled_3yr)
        if country in {"베트남", "중국", "몽골"}:
            group = "핵심관리군"
        elif country in {"일본", "미얀마", "홍콩"}:
            group = "최근증가감시군"
        elif enrolled_3yr < 15 and (rate_3yr or 0) >= 10:
            group = "소수고율군"
        else:
            group = "일반모니터링군"

        risk_rows.append(
            {
                "country": country,
                "risk_group": group,
                "enrolled_2022": sum_year("enrolled_total", 2022),
                "dropout_2022": sum_year("dropout_total", 2022),
                "rate_2022": pct(sum_year("dropout_total", 2022), sum_year("enrolled_total", 2022)),
                "enrolled_2023": sum_year("enrolled_total", 2023),
                "dropout_2023": sum_year("dropout_total", 2023),
                "rate_2023": pct(sum_year("dropout_total", 2023), sum_year("enrolled_total", 2023)),
                "enrolled_2024": sum_year("enrolled_total", 2024),
                "dropout_2024": sum_year("dropout_total", 2024),
                "rate_2024": pct(sum_year("dropout_total", 2024), sum_year("enrolled_total", 2024)),
                "enrolled_3yr": enrolled_3yr,
                "dropout_3yr": dropout_3yr,
                "rate_3yr": rate_3yr,
                "latest_dropout_change_vs_2023": sum_year("dropout_total", 2024)
                - sum_year("dropout_total", 2023),
                "priority_reason": priority_reasons.get(
                    country,
                    "소수 표본의 고율 이탈, 개별 사례 점검 대상"
                    if group == "소수고율군"
                    else "정기 모니터링",
                ),
            }
        )

    group_order = {"핵심관리군": 0, "최근증가감시군": 1, "소수고율군": 2, "일반모니터링군": 3}
    return sorted(
        risk_rows,
        key=lambda row: (
            group_order[row["risk_group"]],
            -row["dropout_3yr"],
            -(row["rate_3yr"] or 0),
            row["country"],
        ),
    )


def build_interventions():
    return [
        {
            "target": "베트남",
            "risk_signal": "최대 규모·최대 이탈. 2023년 15명 이탈 후 2024년 4명으로 개선",
            "pre_arrival": "입국 전 언어·재정·생활비 기대 수준 체크, 베트남어 안내자료",
            "first_4_weeks": "출석·상담 미응답·기숙사 상태를 주간 점검",
            "semester": "국가별 멘토링, 학업보충, 체류 상담 정례화",
            "metric": "베트남 중도탈락률 2% 이하 유지",
        },
        {
            "target": "중국",
            "risk_signal": "2024년 최신 기준 중도탈락 5명으로 증가",
            "pre_arrival": "전공/학사제도 설명과 등록 지속 조건 사전 안내",
            "first_4_weeks": "학업 적응·언어능력·상담 예약 이행 여부 확인",
            "semester": "학과 기반 지도교수/조교 연계 상담",
            "metric": "중국 중도탈락자 전년 대비 감소",
        },
        {
            "target": "몽골",
            "risk_signal": "3년 누적 이탈률 9.9%로 구조적 취약 가능성",
            "pre_arrival": "재정·기숙사·학업 준비도 사전 점검",
            "first_4_weeks": "고위험 학생 개별 면담, 생활 안정 체크",
            "semester": "학업부진 조기경보와 등록 지속 지원",
            "metric": "몽골 중도탈락률 5% 이하",
        },
        {
            "target": "학위과정",
            "risk_signal": "3년 모두 학위과정 이탈 발생: 16명, 16명, 11명",
            "pre_arrival": "전공·졸업요건·언어요건 안내",
            "first_4_weeks": "수강신청, 출석, 초기 과제 제출 여부 확인",
            "semester": "학점·결석·상담이력 기반 조기경보",
            "metric": "학위과정 중도탈락률 3% 이하",
        },
        {
            "target": "어학연수생",
            "risk_signal": "2023년 8명 이탈 후 2024년 2명으로 감소",
            "pre_arrival": "수업 레벨·체류규정·출석 기준 안내",
            "first_4_weeks": "출석률과 레벨 적합성 즉시 점검",
            "semester": "비자/체류, 기숙사, 생활 상담 연계",
            "metric": "어학연수생 중도탈락률 2% 이하",
        },
        {
            "target": "소수고율 국가",
            "risk_signal": "홍콩·네팔·미국 등은 표본이 작아 비율 변동 큼",
            "pre_arrival": "개별 입학 동기와 체류 계획 확인",
            "first_4_weeks": "1:1 체크인",
            "semester": "사례 기반 원인 기록",
            "metric": "중도탈락 사유 100% 기록",
        },
    ]


def build_report(drop_totals, risk_rows, interventions, validations):
    summary_rows = [
        [
            row["basis_year"],
            fmt(row["enrolled_total"]),
            fmt(row["dropout_total"]),
            fmt(row["calc_dropout_rate"], "%"),
            fmt(row["dropout_degree"]),
            fmt(row["degree_dropout_rate"], "%"),
            fmt(row["dropout_language_training"]),
            fmt(row["language_training_dropout_rate"], "%"),
        ]
        for row in drop_totals
    ]
    country_rows = [
        [
            row["risk_group"],
            row["country"],
            fmt(row["enrolled_3yr"]),
            fmt(row["dropout_3yr"]),
            fmt(row["rate_3yr"], "%"),
            fmt(row["dropout_2024"]),
            fmt(row["rate_2024"], "%"),
            row["priority_reason"],
        ]
        for row in risk_rows[:12]
    ]
    course_rows = [
        [
            row["basis_year"],
            fmt(row["enrolled_degree"]),
            fmt(row["dropout_degree"]),
            fmt(row["degree_dropout_rate"], "%"),
            fmt(row["enrolled_language_training"]),
            fmt(row["dropout_language_training"]),
            fmt(row["language_training_dropout_rate"], "%"),
            fmt(row["enrolled_exchange"]),
            fmt(row["dropout_exchange"]),
            fmt(row["exchange_dropout_rate"], "%"),
        ]
        for row in drop_totals
    ]
    intervention_rows = [
        [
            row["target"],
            row["risk_signal"],
            row["first_4_weeks"],
            row["semester"],
            row["metric"],
        ]
        for row in interventions
    ]
    validation_rows = [
        [
            row["source_file"],
            row["check"],
            row["status"],
            fmt(row["expected_total_row"]),
            fmt(row["actual_country_sum"]),
        ]
        for row in validations
    ]

    return f"""# 외국학생 중도탈락 현황 분석 및 타개 실행안

## 1. 분석 기준과 결론

분석 기준은 파일명 연도가 아니라 데이터 내부의 기준연도입니다. 따라서 `외국학생 중도탈락 현황 (대학)_2023.xlsx`는 기준연도 2022년, `_2024.xlsx`는 2023년, `_2025.xlsx`는 2024년 자료로 해석했습니다.

핵심 결론은 세 가지입니다.

1. 전체 중도탈락률은 2022년 4.4%에서 2023년 6.3%로 악화된 뒤 2024년 3.3%로 개선됐습니다.
2. 3년 누적 중도탈락자 53명 중 베트남 27명, 중국 9명, 몽골 7명이 핵심관리 대상입니다.
3. 학위과정 이탈은 매년 반복되고, 어학연수생 이탈은 2023년에 일시적으로 튄 뒤 2024년에 완화됐습니다.

{md_table(["기준연도", "외국 재적학생", "중도탈락", "중도탈락률", "학위 이탈", "학위 이탈률", "어학연수 이탈", "어학연수 이탈률"], summary_rows)}

## 2. 국가별 위험군

국가별 위험도는 `중도탈락자 수`, `중도탈락률`, `재적 규모`를 함께 보았습니다. 소수 국가의 높은 비율은 표본이 작아 개별 사례 점검용으로만 해석해야 합니다.

{md_table(["그룹", "국가", "3년 재적", "3년 이탈", "3년 이탈률", "2024 이탈", "2024 이탈률", "판단 근거"], country_rows)}

## 3. 과정별 진단

학위과정은 3개 기준연도 모두 중도탈락이 반복되어 구조적 관리 대상입니다. 어학연수생은 2023년 8명으로 급증했지만 2024년 2명으로 낮아졌으므로, 당시 원인과 개선 조치가 무엇이었는지 역추적할 가치가 큽니다.

{md_table(["기준연도", "학위 재적", "학위 이탈", "학위 이탈률", "어학연수 재적", "어학연수 이탈", "어학연수 이탈률", "교환 재적", "교환 이탈", "교환 이탈률"], course_rows)}

## 4. 실행 개입안

실무부서는 국가별 관리와 학생 유형별 관리를 분리해서 운영하는 편이 좋습니다. 베트남·중국·몽골은 국가별 관리표를 만들고, 학위과정과 어학연수생은 별도 조기경보 기준을 둡니다.

{md_table(["대상", "위험 신호", "첫 4주 조치", "학기 중 조치", "관리 지표"], intervention_rows)}

## 5. 다음에 수집할 데이터

현재 집계표만으로는 개인별 중도탈락 원인을 확정할 수 없습니다. 다음 분석 단계에서는 익명 개인 단위로 `국적`, `과정`, `입학시기`, `입학유형`, `학과`, `학점`, `출석`, `TOPIK/영어`, `기숙사`, `상담 이력`, `비자 상태`, `중도탈락 사유`를 연결해야 합니다. 개인 단위 제공이 어렵다면 최소한 국가·과정·학기 단위 집계라도 확보해야 합니다.

## 6. 검증 결과

원천 엑셀은 내부 dimension이 `A1`로 저장되어 있어 일반 로딩 시 1행처럼 보일 수 있습니다. 분석에서는 워크시트 dimension을 강제 재계산한 뒤 4-5행 다단 헤더, 7행 합계, 8행부터 국가별 행 구조로 읽었습니다.

{md_table(["파일", "검증 항목", "상태", "기준값", "계산값"], validation_rows)}

## 7. 생성 파일

- `dropout_totals.csv`: 기준연도별 합계 및 과정별 중도탈락률
- `dropout_country_normalized.csv`: 국가별 중도탈락 원자료 정규화본
- `foreign_student_status_country_normalized.csv`: 외국학생 현황 국가별 정규화본
- `dropout_status_joined.csv`: 동일 기준연도·국가 기준 연결본
- `country_risk_table.csv`: 국가별 위험군 및 우선순위 표
- `intervention_matrix.csv`: 대상별 실행 개입 매트릭스
- `validation_checks.csv`: 합계·연도·중도탈락률 검증 결과
"""


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    drop_totals, drop_country, validations = read_dropout_files()
    _, status_country = read_status_files()

    status_index = {(row["basis_year"], row["country"]): row for row in status_country}
    joined_rows = []
    for row in drop_country:
        joined = dict(row)
        status_row = status_index.get((row["basis_year"], row["country"]))
        if status_row:
            joined["status_join_note"] = "matched"
            for key, value in status_row.items():
                if key not in {"source_file", "row_number", "school", "country", "basis_year"}:
                    joined["status_" + key] = value
        else:
            joined["status_join_note"] = "no_matching_foreign_student_status_file_for_basis_year"
        joined_rows.append(joined)

    risk_rows = build_risk_rows(drop_country)
    interventions = build_interventions()

    write_csv(OUT / "dropout_totals.csv", drop_totals)
    write_csv(OUT / "dropout_country_normalized.csv", drop_country)
    write_csv(OUT / "foreign_student_status_country_normalized.csv", status_country)
    write_csv(OUT / "dropout_status_joined.csv", joined_rows)
    write_csv(OUT / "country_risk_table.csv", risk_rows)
    write_csv(OUT / "intervention_matrix.csv", interventions)
    write_csv(OUT / "validation_checks.csv", validations)

    with (OUT / "analysis_summary.json").open("w", encoding="utf-8") as handle:
        json.dump(
            {
                "dropout_totals": drop_totals,
                "country_risk_table": risk_rows[:12],
                "validations": validations,
            },
            handle,
            ensure_ascii=False,
            indent=2,
        )

    report = build_report(drop_totals, risk_rows, interventions, validations)
    (OUT / "foreign_student_dropout_report.md").write_text(report, encoding="utf-8")

    print(OUT.resolve())
    for path in sorted(OUT.iterdir()):
        print(path.name)


if __name__ == "__main__":
    main()

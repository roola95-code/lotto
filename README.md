# 🎱 Lotto Predictor & Auto Runner (로또 번호 자동 수집 및 번호 예측 시스템)

동행복권 최신 당첨 번호를 자동으로 수집하고, 통계 및 머신러닝 기법을 활용하여 추천 로또 번호를 생성해 주는 자동화 프로젝트입니다.

---

## 🚀 빠른 시작 (원샷 실행)

윈도우 환경에서는 **`run_lotto.bat`** 파일을 더블클릭하면 0단계부터 4단계까지 자동으로 한 번에 실행됩니다.

1. `run_lotto.bat` 더블클릭 실행
2. `lotto_data.xlsx`에서 최신 당첨번호, 그룹별 당첨 결과 및 누적 통계(`그룹별_당첨통계` 시트) 확인
3. 완료 후 생성된 `recommended_lotto_all_25.txt` / `recommended_lotto_15.txt` 파일에서 다음 주 추천 번호 확인

---

## 🛠️ 주요 기능 및 구성 파일

| 파일명 | 설명 |
| :--- | :--- |
| **`run_lotto.bat`** | 전체 파이프라인(0단계~4단계)을 한 번에 실행해 주는 원샷 배치 파일 |
| **`lotto_auto_update.py`** | 동행복권 API에서 최신 회차 당첨 번호를 수집하여 `lotto_data.xlsx` 업데이트 (`추첨일`/`1등당첨금` 서식 반영) |
| **`update_lotto_feature.py`** | 로또 데이터 통계 칼럼 및 머신러닝 특성(Feature) 자동 계산 |
| **`check_lotto_results.py`** | 5개 그룹 25세트 추천 번호와 실제 당첨 번호를 비교하여 `lotto_data.xlsx`에 등수 및 그룹별 누적 통계 기록 |
| **`lotto_excel_utils.py`** | 날짜/당첨금 서식 정리 및 다중 시트를 보존하며 엑셀을 저장하는 공용 유틸리티 |
| **`gemini-code-1785640123148.py`** | 중복 번호 강조 및 엑셀 시각화 서식 적용 |
| **`lotto_predictor2.py`** | 5개 AI 그룹 25세트(`recommended_lotto_all_25.txt`) 및 15세트(`recommended_lotto_15.txt`) 추천 생성 및 `history/` 백업 |
| **`lotto_data.xlsx`** | 역대 당첨 데이터, 회차별 그룹 당첨 결과, `그룹별_당첨통계`, `추천번호_상세기록` 시트 포함 |
| **`history/`** | 회차별 25세트 추천 번호 원본 백업 폴더 (`recommended_{회차}_all_25.txt`) |

---

## 📋 단계별 실행 설명

```mermaid
flowchart LR
    A["lotto_auto_update.py<br>(최신 회차 당첨번호 수집)"] --> B["update_lotto_feature.py<br>(통계 특성 계산)"]
    B --> C["check_lotto_results.py<br>(5개 그룹 당첨 비교/통계)"]
    C --> D["gemini-code...py<br>(엑셀 서식 적용)"]
    D --> E["lotto_predictor2.py<br>(다음 회차 25세트/15세트 추천)"]
```

1. **STEP 0 (당첨번호 수집)**: 동행복권 API와 통신하여 최신 회차 번호를 누락 없이 엑셀에 추가하고 날짜(`YYYY년 M월 D일`)·당첨금(`#,###원`) 형식으로 정리합니다.
2. **STEP 1 (통계 계산)**: 출현 빈도, 연속 번호, 합계 등 예측에 필요한 데이터를 분석합니다.
3. **STEP 2 (추천번호 당첨 비교)**: 지난주 `recommended_lotto_all_25.txt`의 5개 그룹 추천 번호와 실제 당첨 번호를 비교해 몇 등인지 `lotto_data.xlsx`에 누적 기록합니다.
4. **STEP 3 (엑셀 서식)**: 엑셀 파일에서 중복 번호를 한눈에 볼 수 있도록 노란색으로 하이라이트합니다.
5. **STEP 4 (번호 추천)**: 다음 회차 추천 번호 5개 그룹(25세트)과 15세트를 생성하고 `history/`에 보관합니다.

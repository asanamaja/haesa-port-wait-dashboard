# ⚓ 항구별 선박 대기시간 대시보드

해사소프트웨어 Mini Project (주제 1-20, 해양 / Streamlit + pandas) — 1반 20230580 최재윤

가상 입항 데이터(5개 항구 × 90일, 약 4,100건)로 항구·선종·기간별 선박 대기시간을 비교하고 장기 대기 선박을 찾는 대시보드입니다.
대기시간 = 선석 접안시각 − 묘박지 도착시각.

## 실행
```
pip install -r requirements.txt
python generate_data.py      # (선택) 데이터 재생성. 앱 첫 실행 시 없으면 자동 생성
streamlit run app.py
```

## 기능
- 사이드바 필터: 항구, 선종, 기간, 장기 대기 기준(12~72h 슬라이더)
- KPI: 입항 건수, 평균·P90 대기, 장기 대기 척수
- 탭: 항구별 비교 / 일별 추이(3일 이동평균) / 선종×항구 표 / 장기 대기 선박 + CSV 다운로드
- CSV 직접 업로드 지원 (컬럼: call_id, vessel_name, vessel_type, port, arrival_time, berth_time, departure_time)

## 구성
| 파일 | 설명 |
|---|---|
| `generate_data.py` | 가상 데이터 생성 |
| `analysis.py` | pandas 집계 함수 |
| `app.py` | Streamlit 화면 |
| `make_slides.py` | 15주차 발표자료 생성 |
| `slides/15주차_발표자료_항구별선박대기시간대시보드.pptx` | 15주차 발표자료 |

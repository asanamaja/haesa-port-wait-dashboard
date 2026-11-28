"""가상 선박 입항 데이터 생성기 (외부 API/다운로드 없음).

항구 도착(묘박지 도착) -> 선석 접안까지의 대기시간을 포함한 입항 기록을 만든다.
"""
import numpy as np
import pandas as pd

RNG = np.random.default_rng(2026)

# 항구별 (일평균 입항 척수, 평균 대기시간[h], 혼잡 변동성)
PORTS = {
    "부산항": (14, 9.0, 0.55),
    "인천항": (9, 6.5, 0.50),
    "울산항": (8, 11.0, 0.60),
    "광양항": (7, 7.5, 0.45),
    "평택·당진항": (6, 5.0, 0.40),
}
# 선종별 (비중, 대기 배수)
TYPES = {"컨테이너선": (0.40, 0.8), "벌크선": (0.25, 1.3), "유조선": (0.20, 1.5), "자동차운반선": (0.15, 0.7)}
NAMES = ["해성", "동양", "한라", "태평", "대원", "새한", "청해", "금강", "서해", "남해", "한빛", "우주"]


def generate(days: int = 90, start: str = "2026-08-01") -> pd.DataFrame:
    rows, vid = [], 0
    t0 = pd.Timestamp(start)
    tnames, tp = list(TYPES), [v[0] for v in TYPES.values()]
    for port, (rate, mean_wait, vol) in PORTS.items():
        for d in range(days):
            day = t0 + pd.Timedelta(days=d)
            # 주말엔 입항이 약간 늘고(선석 휴무), 태풍 등 이벤트일엔 대기가 급증
            n = RNG.poisson(rate * (1.15 if day.weekday() >= 5 else 1.0))
            storm = 1.0 + (RNG.random() < 0.04) * RNG.uniform(1.5, 3.0)
            for _ in range(n):
                vt = RNG.choice(tnames, p=tp)
                hour = RNG.choice(24, p=_hour_p())
                arr = day + pd.Timedelta(hours=int(hour), minutes=int(RNG.integers(0, 60)))
                wait = RNG.lognormal(np.log(mean_wait * TYPES[vt][1]), vol) * storm
                wait = min(wait, 120.0)
                berth = arr + pd.Timedelta(hours=round(float(wait), 2))
                stay = float(RNG.uniform(8, 40))
                vid += 1
                rows.append({
                    "call_id": f"C{vid:05d}",
                    "vessel_name": f"{RNG.choice(NAMES)}{RNG.integers(1, 99):02d}호",
                    "vessel_type": vt,
                    "port": port,
                    "arrival_time": arr,
                    "berth_time": berth,
                    "departure_time": berth + pd.Timedelta(hours=round(stay, 2)),
                })
    df = pd.DataFrame(rows).sort_values("arrival_time").reset_index(drop=True)
    return df


def _hour_p():
    p = np.array([1.0] * 24)
    p[6:18] = 1.6  # 주간 도착 비중 높음
    return p / p.sum()


if __name__ == "__main__":
    df = generate()
    df.to_csv("data/vessel_calls.csv", index=False, encoding="utf-8-sig")
    print(f"{len(df)}건 생성 -> data/vessel_calls.csv")

"""대기시간 계산 및 집계 함수 (pandas)."""
import pandas as pd


def load(path_or_buf) -> pd.DataFrame:
    df = pd.read_csv(path_or_buf, parse_dates=["arrival_time", "berth_time", "departure_time"])
    df["wait_hours"] = (df["berth_time"] - df["arrival_time"]).dt.total_seconds() / 3600
    df["date"] = df["arrival_time"].dt.floor("D")
    df["weekday"] = df["arrival_time"].dt.dayofweek
    return df


def port_summary(df: pd.DataFrame) -> pd.DataFrame:
    g = df.groupby("port")["wait_hours"]
    out = pd.DataFrame({
        "입항 건수": g.size(),
        "평균 대기(h)": g.mean(),
        "중앙값(h)": g.median(),
        "P90(h)": g.quantile(0.9),
        "최대(h)": g.max(),
    }).round(1)
    return out.sort_values("평균 대기(h)", ascending=False)


def daily_wait(df: pd.DataFrame) -> pd.DataFrame:
    return df.pivot_table(index="date", columns="port", values="wait_hours", aggfunc="mean").round(2)


def type_wait(df: pd.DataFrame) -> pd.DataFrame:
    return df.pivot_table(index="port", columns="vessel_type", values="wait_hours", aggfunc="mean").round(1)


def long_wait(df: pd.DataFrame, threshold_h: float) -> pd.DataFrame:
    cols = ["call_id", "vessel_name", "vessel_type", "port", "arrival_time", "berth_time", "wait_hours"]
    return df[df["wait_hours"] >= threshold_h][cols].sort_values("wait_hours", ascending=False).round({"wait_hours": 1})

"""Filter parcels and score how likely the owner is to sell on terms."""
import re

import pandas as pd


def _has_code(series: pd.Series, codes: list[str]) -> pd.Series:
    pat = r"(?:^|[\s,;/])(?:" + "|".join(map(re.escape, codes)) + r")(?:$|[\s,;/])"
    return series.str.contains(pat, regex=True)


def _matches(series: pd.Series, keywords: list[str]) -> pd.Series:
    padded = " " + series + " "
    return padded.str.contains("|".join(keywords), regex=True)


def apply_filters(df: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    f = cfg["filters"]
    keep = df["acres"].between(f["min_acres"], f["max_acres"])
    if f.get("exclude_homestead"):
        keep &= ~_has_code(df["exemptions"], cfg["homestead_codes"])
    keep &= df["improvement_value"] <= f["max_improvement_value"]
    return df[keep].copy()


def score(df: pd.DataFrame, cfg: dict) -> pd.DataFrame:
    w = cfg["scoring"]
    home_state = cfg["state"].upper()
    today = pd.Timestamp.today()
    years_held = (today - df["deed_date"]).dt.days / 365.25

    flags = pd.DataFrame(index=df.index)
    flags["ag_or_wildlife_exemption"] = _has_code(df["exemptions"], cfg["ag_codes"])
    flags["out_of_state_owner"] = (df["mail_state"] != "") & (df["mail_state"] != home_state)
    # In-state absentee: Texas mailing address whose city isn't in the land's address
    lives_elsewhere = df.apply(
        lambda r: r["mail_city"] != "" and r["mail_city"] not in str(r["situs_addr"]).upper(),
        axis=1,
    )
    flags["in_state_absentee"] = ~flags["out_of_state_owner"] & lives_elsewhere
    flags["held_15_plus_years"] = years_held >= 15
    flags["held_30_plus_years"] = years_held >= 30
    flags["estate_or_heirs"] = _matches(df["owner_name"], cfg["estate_keywords"])
    flags["llc_or_trust"] = _matches(df["owner_name"], cfg["entity_keywords"])
    flags["raw_land"] = df["improvement_value"] < 5000
    owner_counts = df["owner_name"].map(df["owner_name"].value_counts())
    flags["multiple_parcels_same_owner"] = owner_counts > 1

    df = df.copy()
    df["score"] = sum(flags[k].fillna(False).astype(int) * pts for k, pts in w.items())
    df["years_held"] = years_held.round(1)
    df["why"] = flags.apply(lambda r: ", ".join(k for k in w if r.get(k)), axis=1)
    return df.sort_values(["score", "acres"], ascending=[False, False])


def mailing_list(scored: pd.DataFrame) -> pd.DataFrame:
    """One row per owner (no mailing someone 5 times), best score kept."""
    agg = (
        scored.groupby(["owner_name", "mail_addr1", "mail_city", "mail_state", "mail_zip"], dropna=False)
        .agg(
            parcels=("parcel_id", "count"),
            total_acres=("acres", "sum"),
            best_score=("score", "max"),
            parcel_ids=("parcel_id", lambda s: "; ".join(s)),
            why=("why", "first"),
        )
        .reset_index()
        .sort_values("best_score", ascending=False)
    )
    return agg

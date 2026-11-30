"""Run: python -m landscout.cli data/raw/comal_export.csv --config config/comal.yaml"""
import argparse
from pathlib import Path

import yaml

from . import ingest, score


def main() -> None:
    ap = argparse.ArgumentParser(description="Rank land owners worth a letter.")
    ap.add_argument("export", help="Appraisal district export (CSV, XLSX or TXT)")
    ap.add_argument("--config", default="config/comal.yaml")
    ap.add_argument("--out", default="output")
    ap.add_argument("--top", type=int, default=250, help="Rows in the mailing list")
    args = ap.parse_args()

    cfg = yaml.safe_load(Path(args.config).read_text())
    df = ingest.load(args.export, cfg["columns"])
    total = len(df)
    df = score.apply_filters(df, cfg)
    ranked = score.score(df, cfg)
    mail = score.mailing_list(ranked).head(args.top)

    out = Path(args.out)
    out.mkdir(exist_ok=True)
    tag = cfg["county"].lower()
    ranked.to_csv(out / f"{tag}_ranked_parcels.csv", index=False)
    mail.to_csv(out / f"{tag}_mailing_list.csv", index=False)

    print(f"{total:,} parcels loaded -> {len(df):,} passed filters -> {len(mail):,} owners to mail")
    print(mail[["owner_name", "total_acres", "best_score", "why"]].head(10).to_string(index=False))


if __name__ == "__main__":
    main()

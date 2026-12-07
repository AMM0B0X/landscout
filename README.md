# LandScout

**Live site: https://amm0b0x.github.io/landscout/**

Finds off-market land owners worth a letter — starting with Comal County, TX.

Feed it a county appraisal district export → get a ranked parcel list and a
de-duplicated mailing list (one row per owner).

## Quick start

```bash
pip install -r requirements.txt
python -m landscout.cli tests/sample_comal.csv --config config/comal.yaml
```

Then, with real data:

1. Drop the Comal Appraisal District export in `data/raw/` (git-ignored).
2. Open `config/comal.yaml` and match the `columns:` map to the file's headers.
   If a header is wrong, the script tells you exactly which ones it found.
3. Run:
   ```bash
   python -m landscout.cli data/raw/<file>.csv --config config/comal.yaml --top 250
   ```
4. Results land in `output/`:
   - `comal_ranked_parcels.csv` — every parcel that passed filters, scored
   - `comal_mailing_list.csv` — one row per owner, best first, with the reasons

## What raises a score

Ag or wildlife exemption, out-of-state owner, held 15+/30+ years, estate or
heirs on the title, raw land, one owner holding several parcels. LLCs and
trusts lose a few points. All weights live in the config, so tune them.

## Roadmap

- [ ] Comal real export wired in
- [ ] County clerk overlay: no deed of trust recorded (free and clear), probate
- [x] Permit check tab on the site (records owner, search links, records requests, permit log)
- [ ] Automatic permit pulls from the New Braunfels portal per parcel
- [ ] Buildability report per parcel: FEMA flood, soils/septic, well depths, access
- [ ] Add Gonzales, Wilson, Karnes, Atascosa, Medina, Fayette configs
- [ ] Simple web front end

## The mothership website

`docs/index.html` is the LandScout home base: owner-financing insert, buyer's
guide, playbook, Comal sources, toolkit and guardrails.

To put it live on GitHub Pages: repo **Settings → Pages → Source: Deploy from a
branch → `main` / `/docs`**. It will be at `https://<your-username>.github.io/landscout/`.
To update it, edit `docs/index.html` (the update log is near the bottom of the
script) and push.

## Dead-owner lead sorter (delinquent tax roll)

```bash
python -m landscout.taxroll "data/raw/Delinquent Tax Roll 12.07.26.zip" --out output/dead_owner_leads.xlsx
```

Reads the Comal tax office's fixed-width MM/MR files (zip or folder) and writes an Excel
workbook: dead-owner leads, 1+ acre tracts, and all real property. Each row has a score with
reasons, acres, years delinquent, amount due, ROAM search fields (book/page, subdivision/lot/block,
last name, abstract), a link to the appraisal district property page, and Visited?/Decision/Notes
columns. Owner data stays local: `data/raw/` and `output/` are git-ignored.

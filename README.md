# ghostfolio-xtb-importer

Imports an XTB history export (zip of xlsx files) into [Ghostfolio](https://github.com/ghostfolio/ghostfolio):
closed and open positions, dividends and cash balance, for PLN, IKE, IKZE, USD, EUR and GBP accounts.

> **Every import replaces all activities** of each account found in the zip, including ones you added by hand.
> Accounts are matched by name (`XTB`, `XTB IKE`, `XTB IKZE`, `XTB USD`, ...). Back up Ghostfolio and start with `--dry-run`.

Always export the **full history** from XTB (date from 2006-01-01). Partial exports are refused before anything is deleted.

## Usage

```bash
cp .env.example .env      # set the URL and your Ghostfolio security token
mkdir -p data/input       # put the XTB zip here
docker build -t ghostfolio-xtb-importer .

docker run --rm --env-file .env -v "$PWD/data:/data" ghostfolio-xtb-importer --dry-run /data/input/export.zip
docker run --rm --env-file .env -v "$PWD/data:/data" ghostfolio-xtb-importer /data/input/export.zip
docker run --rm --env-file .env ghostfolio-xtb-importer --diagnose
```

If Ghostfolio runs in Docker, add `--network <its network>`. Imported zips are moved to `data/archive`.
Exports and logs contain your financial data; `data/` is git-ignored.

Ticker suffixes are mapped to Yahoo Finance in `SUFFIX_MAP` (`import.py`): PL, US, DE and UK are supported.
Not affiliated with XTB or Ghostfolio.

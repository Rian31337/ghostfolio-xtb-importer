# ghostfolio-xtb-importer

Import your XTB history export into [Ghostfolio](https://github.com/ghostfolio/ghostfolio), including Polish IKE and IKZE accounts.

```mermaid
flowchart LR
    A[XTB export .zip] --> B[Parse all files] --> C{Safety checks}
    C -- fail --> D[Refused, nothing changed]
    C -- pass --> E[Replace activities in Ghostfolio] --> F[Zip archived]
```

> [!WARNING]
> Every import **replaces all activities** of each account found in the zip, including ones you added by hand.
> Accounts are matched by name. Back up Ghostfolio and start with `--dry-run`.

## What it imports

- Closed positions, as BUY + SELL
- Open positions, as BUY per lot
- Dividends, in the account currency
- Free cash, as the account balance

| File prefix | Ghostfolio account | Currency |
|---|---|---|
| `PLN_` | XTB | PLN |
| `IKE_` | XTB IKE | PLN |
| `IKZE_` | XTB IKZE | PLN |
| `USD_` | XTB USD | USD |
| `EUR_` | XTB EUR | EUR |
| `GBP_` | XTB GBP | GBP |

Missing accounts are created automatically.

## Quick start

1. In XTB, export the **full history** (date from 2006-01-01) as a zip.
2. Configure and build:

   ```bash
   git clone https://github.com/Rian31337/ghostfolio-xtb-importer.git
   cd ghostfolio-xtb-importer
   cp .env.example .env      # Ghostfolio URL and security token
   mkdir -p data/input       # put the zip here
   docker build -t ghostfolio-xtb-importer .
   ```

3. Check first, then import:

   ```bash
   docker run --rm --env-file .env -v "$PWD/data:/data" ghostfolio-xtb-importer --dry-run /data/input/export.zip
   docker run --rm --env-file .env -v "$PWD/data:/data" ghostfolio-xtb-importer /data/input/export.zip
   ```

If Ghostfolio runs in Docker, add `--network <its network>`. To look for duplicate activities, run the image with `--diagnose`.

## Safety checks

The whole zip is refused before anything is deleted if:

- the file names or sheet layout are not recognised,
- an account that has activities would end up empty,
- the export starts later than the oldest activity already in Ghostfolio,
- the account currency does not match.

## Privacy

Exports and logs contain your financial data. `data/` and `.env` are git-ignored; keep them private.

## Status and limitations

Adapted from a private homelab setup.

**Tested:** parsing of closed positions, dividends and cash balance, on one small synthetic file.

**Not tested in this public version:**
- the Docker build
- a full import into a running Ghostfolio
- open positions, and PLN, IKZE, USD, EUR and GBP files

**Not done:**
- There are no automated tests or CI in the repo.
- Only `.PL`, `.US`, `.DE` and `.UK` tickers are mapped. Others are assumed to be in PLN, with a warning; extend `SUFFIX_MAP` in `import.py`.
- Deposits, withdrawals, interest and taxes are not imported as separate entries.
- An import is not atomic: if it fails midway, fix the cause and run it again. Activities Ghostfolio rejects are skipped and listed in the log.
- Dependencies are not pinned.

Not affiliated with XTB or Ghostfolio.

## License

No license has been chosen yet, so all rights are reserved for now.

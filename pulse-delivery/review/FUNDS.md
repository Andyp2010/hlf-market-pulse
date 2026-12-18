# KiwiSaver fund returns • review only

This is a partial data feed for My HLF. It has a separate identifier and makes no changes to the current 170-series catalogue, public Pages deployment, aliases or article bubbles. No provider rankings or personal investment recommendations are made.

## Reproduce the review

From the repository root use Python 3.12 and install pypdf 6.21.4. Run these in an isolated checkout.

    python -B pulse-delivery/test_fund_returns.py
    python -B pulse-delivery/fund_returns.py

The second command checks the previous and latest listed quarters from the [Simplicity documents](https://simplicity.kiwi/kiwisaver/documents) and [NZ Funds documents](https://www.nzfunds.co.nz/investments/kiwisaver/documents/) pages. Only recognised links enter the review, so new names or layouts may require a parser change. It writes the validated feed to _site/kiwisaver-fund-returns/data.json and history to pulse-delivery/state. The initial review file contains source URLs, SHA-256 digests and publication dates. Older periods remain in the output, with replaced observations recorded separately. A missing previous fund, duplicate identity, older release or failed acquisition blocks replacement. Do not promote a held release.

## Audit at 19 December 2026 NZ

13 distinct fund-quarter pairs in two schemes across June and September. The annual and annualised five-year readings use the statutory after-charges-and-tax line and can be negative. A personal PIR, contributions, transaction fees and timing can change an investor’s own result. Prior performance is no guarantee of future results.

Seven reports were withheld. Simplicity Default, Defensive and High Growth did not have an unambiguous date or a parseable pair for both quarters. The NZ Funds Balanced June pair also failed. This does not imply zero performance or that the funds were inactive. Provider selection, past filing coverage, disclosure document formats, funds with no five-year history, fund mergers and historical names remain open. This sample is for verification and must never be counted as market-wide coverage.

## All-provider gate

The Companies Office Disclose Register requires organisation approval. Once approved, run the script with --register-review and supply DISCLOSE_KEY and DISCLOSE_ORGANISATION as secrets. Compare production access headers, pagination, issuer identity, active status, field units, reporting date, previous annual returns and after-tax basis against the approved specification and filings. The register reader is fixture-tested only. It writes a separate disclose-review.json. A register update timestamp is not a public release date. Never publish raw account details, credentials or review logs.

The included workflow patch can be reviewed and applied with git apply after approval. Run an audit before promotion. It keeps acquisition separate, restores the last verified fund file on a failed check and does not publish register review output. The preview reads checked review data while the production feed is absent. No administrator action on the current update schedule is required to use the preview.

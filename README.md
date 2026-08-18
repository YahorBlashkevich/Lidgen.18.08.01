# leadscout-pl

**Keyword-economics research tool for local-service lead generation campaigns in Poland.**

`leadscout-pl` is a small research tool built for planning performance-marketing
campaigns that generate phone-call leads for local service businesses (towing,
plumbing, locksmiths, pest control, and similar trades) across the Polish
market. Before launching a paid campaign in a given city, it's important to
know roughly what a click / call will cost there, and whether that cost still
leaves room for profit once the lead is resold to a service provider.

Manually checking this city-by-city and niche-by-niche in Google Ads' Keyword
Planner does not scale past a handful of combinations. This tool automates
that research step using the official **Google Ads API** (Keyword Plan
historical metrics service) — the same data Keyword Planner shows in the UI,
just retrieved programmatically so dozens of cities and niches can be
evaluated systematically instead of one at a time.

## What it does

1. Takes an input spreadsheet listing:
   - a set of niches (local service categories), each with a Polish keyword
     list, an optional extended keyword list (Ukrainian / Russian / English
     variants, relevant given Poland's sizeable Ukrainian- and
     Russian-speaking population), an assumed resale price per call, and an
     assumed call-to-order conversion rate;
   - a list of target cities.
2. For every niche × city × keyword-language-variant combination, it queries
   the Google Ads API for average monthly search volume and the top-of-page
   bid range (used as an estimated cost-per-click proxy).
3. It computes the maximum sustainable lead cost per niche (`sale price ×
   conversion rate`) and classifies every combination into a simple tier:
   *profitable*, *marginal — proceed carefully*, or *not viable*.
4. Results are written to an Excel report, sorted so the most promising
   niche/city combinations surface first.

Every combination is queried as an **independent API call** — nothing is
batched or averaged across niches or cities — so every row in the output is
individually auditable against a single, specific query.

## Why this approach

Estimating unit economics *before* spending any ad budget is standard
practice in performance marketing: a campaign is only worth launching in a
market where the cost of acquiring a lead is comfortably below what that lead
can be resold for. This tool exists to make that pre-launch research
systematic across many small local markets rather than relying on
spot-checking a handful of them.

## Status

Early-stage personal project — this is a new build, not yet running against
production ad accounts. See `GUIDE.md` for setup, and `input_template.xlsx`
for the expected input format.

## Tech

Python, [`google-ads`](https://github.com/googleads/google-ads-python)
(official Google Ads API client library), pandas / openpyxl for the
spreadsheet I/O.

## Setup

See [`GUIDE.md`](./GUIDE.md) for the full walkthrough (Google Ads manager
account, API access, credentials, running the script).

```bash
pip install -r requirements.txt
cp google-ads.yaml.example google-ads.yaml   # fill in your own credentials, never commit this file
python keyword_checker.py --input input_template.xlsx --output report.xlsx --customer-id 1234567890
```

#!/usr/bin/env python3
"""
leadscout-pl / keyword_checker.py

Pulls average CPC and search volume from the Google Ads API (Keyword Plan
historical metrics) for every niche x city x language-variant combination
defined in an input Excel file, and writes a sorted / tiered report back
out as Excel.

DESIGN NOTE ON GRANULARITY
---------------------------
Every (niche, city, language-variant) combination is sent as its OWN,
separate API request. Nothing is batched across niches or cities, by
design -- results always map 1:1 back to a single row you can audit.
With ~10 niches x 50 cities x 2 language variants that's about 1,000
calls, comfortably inside the 15,000 operations/day Basic Access quota.

DESIGN NOTE ON "LANGUAGE VARIANTS"
------------------------------------
The Google Ads API's `language` field on a historical-metrics request is
a single market/audience filter (e.g. "show me stats for the Polish
market"), not a filter on what language the query text is written in.
So the two variants you asked for ("PL only" vs "PL+UK+RU+EN") are
implemented here as two different KEYWORD TEXT LISTS sent under the same
language filter (Polish), not as two different `language` values. If you
want to instead test with the language filter itself switched to
Ukrainian/Russian/English, change LANGUAGE_FOR_ALL_REQUESTS below --
but note the API only accepts one language per request, so mixing
languages in a single call the way the UI dropdown sometimes implies is
not possible; you'd need a separate call per language filter too.

SETUP
-----
1. pip install -r requirements.txt
2. Copy google-ads.yaml.example -> google-ads.yaml and fill in your
   developer_token / client_id / client_secret / refresh_token /
   login_customer_id. See GUIDE.md for how to obtain these.
   NEVER commit google-ads.yaml to git -- it's already in .gitignore.
3. Fill in input_template.xlsx with your niches, cities and price
   assumptions (see the sheet headers for what each column means).
4. Run:
       python keyword_checker.py --input input_template.xlsx --output report.xlsx

The script only reads credentials from google-ads.yaml; it never prints
or logs them.
"""

from __future__ import annotations

import argparse
import logging
import sys
import time
from pathlib import Path

import pandas as pd

try:
    from google.ads.googleads.client import GoogleAdsClient
    from google.ads.googleads.errors import GoogleAdsException
except ImportError:
    print("Missing dependency: pip install -r requirements.txt", file=sys.stderr)
    raise

API_VERSION = "v21"  # bump this to whatever the current API version is when you set up

LANGUAGE_CONSTANTS = {
    "pl": "languageConstants/1030",
    "uk": "languageConstants/1036",
    "ru": "languageConstants/1031",
    "en": "languageConstants/1000",
}

# See "DESIGN NOTE ON LANGUAGE VARIANTS" above -- this stays Polish for
# both keyword-text variants unless you deliberately change it.
LANGUAGE_FOR_ALL_REQUESTS = LANGUAGE_CONSTANTS["pl"]

REQUEST_PAUSE_SECONDS = 0.3  # be gentle on the API / your daily quota
SAVE_EVERY_N_ROWS = 25  # write partial progress to disk periodically

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("keyword_checker")


# --------------------------------------------------------------------------
# Google Ads API helpers
# --------------------------------------------------------------------------

def load_client(config_path: str) -> GoogleAdsClient:
    return GoogleAdsClient.load_from_storage(config_path, version=API_VERSION)


def resolve_geo_targets(client: GoogleAdsClient, customer_id: str, city_names: list[str]) -> dict[str, str | None]:
    """Resolve a list of Polish city names to geoTargetConstant resource names.

    Cached once per city (geo doesn't depend on niche or language), so this
    runs 50 times total, not 1000.
    """
    gtc_service = client.get_service("GeoTargetConstantService")
    resolved: dict[str, str | None] = {}

    for city_name in city_names:
        request = client.get_type("SuggestGeoTargetConstantsRequest")
        request.locale = "pl"
        request.country_code = "PL"
        request.location_names.names.append(city_name)

        try:
            response = gtc_service.suggest_geo_target_constants(request=request)
        except GoogleAdsException as ex:
            log.error("Geo lookup failed for %r: %s", city_name, ex)
            resolved[city_name] = None
            continue

        match = None
        for suggestion in response.geo_target_constant_suggestions:
            gtc = suggestion.geo_target_constant
            if gtc.country_code == "PL":
                match = gtc.resource_name
                break

        if match is None:
            log.warning("No Polish geo target found for city %r -- skipping it.", city_name)
        resolved[city_name] = match
        time.sleep(REQUEST_PAUSE_SECONDS)

    return resolved


def fetch_metrics(
    client: GoogleAdsClient,
    customer_id: str,
    keywords: list[str],
    geo_resource_name: str,
) -> list[dict]:
    """One isolated call: a single niche's keyword list, a single city,
    a single language variant."""
    idea_service = client.get_service("KeywordPlanIdeaService")
    request = client.get_type("GenerateKeywordHistoricalMetricsRequest")
    request.customer_id = customer_id
    request.keywords.extend(keywords)
    request.geo_target_constants.append(geo_resource_name)
    request.language = LANGUAGE_FOR_ALL_REQUESTS
    request.keyword_plan_network = client.enums.KeywordPlanNetworkEnum.GOOGLE_SEARCH

    try:
        response = idea_service.generate_keyword_historical_metrics(request=request)
    except GoogleAdsException as ex:
        log.error("Metrics call failed: %s", ex)
        return []

    micros = 1_000_000
    rows = []
    for result in response.results:
        m = result.keyword_metrics
        low_bid = m.low_top_of_page_bid_micros / micros if m.low_top_of_page_bid_micros else None
        high_bid = m.high_top_of_page_bid_micros / micros if m.high_top_of_page_bid_micros else None
        est_cpc = None
        if low_bid is not None and high_bid is not None:
            est_cpc = round((low_bid + high_bid) / 2, 2)

        rows.append(
            {
                "matched_keyword": result.text,
                "avg_monthly_searches": m.avg_monthly_searches or None,
                "competition": m.competition.name if m.competition else None,
                "low_top_of_page_bid_pln": low_bid,
                "high_top_of_page_bid_pln": high_bid,
                "estimated_cpc_pln": est_cpc,
            }
        )
    return rows


# --------------------------------------------------------------------------
# Input / output handling
# --------------------------------------------------------------------------

def load_input(path: str) -> tuple[pd.DataFrame, pd.DataFrame]:
    niches = pd.read_excel(path, sheet_name="Niches")
    cities = pd.read_excel(path, sheet_name="Cities")
    required_niche_cols = {"niche_name", "keywords_pl", "keywords_extra", "sale_price_pln", "call_to_order_rate"}
    missing = required_niche_cols - set(niches.columns)
    if missing:
        raise ValueError(f"Niches sheet is missing columns: {missing}")
    if "city_name" not in cities.columns:
        raise ValueError("Cities sheet must have a 'city_name' column")
    return niches, cities


def split_keywords(cell: object) -> list[str]:
    if pd.isna(cell) or not str(cell).strip():
        return []
    return [kw.strip() for kw in str(cell).split(";") if kw.strip()]


def tier_for(estimated_cpc: float | None, max_lead_cost: float) -> str:
    if estimated_cpc is None:
        return "no data"
    if estimated_cpc <= 0.5 * max_lead_cost:
        return "выгодно"
    if estimated_cpc <= max_lead_cost:
        return "средне / осторожно"
    return "не подходит"


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", default="input_template.xlsx", help="Path to filled-in input workbook")
    parser.add_argument("--output", default="report.xlsx", help="Path to write the results workbook")
    parser.add_argument("--config", default="google-ads.yaml", help="Path to google-ads.yaml credentials file")
    parser.add_argument(
        "--customer-id",
        required=True,
        help="Client account ID (the account whose keyword plan quota you're spending), digits only, no dashes",
    )
    args = parser.parse_args()

    client = load_client(args.config)
    niches, cities = load_input(args.input)

    city_names = cities["city_name"].dropna().astype(str).tolist()
    log.info("Resolving %d cities to geo targets...", len(city_names))
    geo_map = resolve_geo_targets(client, args.customer_id, city_names)

    results: list[dict] = []
    combos = []
    for _, niche in niches.iterrows():
        kws_pl = split_keywords(niche["keywords_pl"])
        kws_extra = split_keywords(niche["keywords_extra"])
        if not kws_pl:
            log.warning("Niche %r has no keywords_pl -- skipping.", niche["niche_name"])
            continue
        variants = {"pl_only": kws_pl, "pl_uk_ru_en": kws_pl + kws_extra}
        for city_name, geo_rn in geo_map.items():
            if geo_rn is None:
                continue
            for variant_name, kw_list in variants.items():
                combos.append((niche, city_name, geo_rn, variant_name, kw_list))

    log.info("Total combinations to check: %d", len(combos))

    max_lead_cost_cache = {}

    for i, (niche, city_name, geo_rn, variant_name, kw_list) in enumerate(combos, start=1):
        niche_name = niche["niche_name"]
        sale_price = float(niche["sale_price_pln"])
        conv_rate = float(niche["call_to_order_rate"])
        max_lead_cost = max_lead_cost_cache.setdefault(niche_name, round(sale_price * conv_rate, 2))

        log.info("[%d/%d] %s | %s | %s", i, len(combos), niche_name, city_name, variant_name)
        metrics_rows = fetch_metrics(client, args.customer_id, kw_list, geo_rn)
        time.sleep(REQUEST_PAUSE_SECONDS)

        if not metrics_rows:
            results.append(
                {
                    "niche": niche_name,
                    "city": city_name,
                    "language_variant": variant_name,
                    "matched_keyword": None,
                    "avg_monthly_searches": None,
                    "competition": None,
                    "low_top_of_page_bid_pln": None,
                    "high_top_of_page_bid_pln": None,
                    "estimated_cpc_pln": None,
                    "max_lead_cost_pln": max_lead_cost,
                    "tier": "no data",
                }
            )
            continue

        for row in metrics_rows:
            row["niche"] = niche_name
            row["city"] = city_name
            row["language_variant"] = variant_name
            row["max_lead_cost_pln"] = max_lead_cost
            row["tier"] = tier_for(row["estimated_cpc_pln"], max_lead_cost)
            results.append(row)

        if i % SAVE_EVERY_N_ROWS == 0:
            pd.DataFrame(results).to_excel(args.output, index=False)
            log.info("Progress saved (%d/%d combos done)", i, len(combos))

    df = pd.DataFrame(results)
    tier_order = {"выгодно": 0, "средне / осторожно": 1, "не подходит": 2, "no data": 3}
    df["_sort"] = df["tier"].map(tier_order).fillna(9)
    df = df.sort_values(["_sort", "estimated_cpc_pln"], na_position="last").drop(columns="_sort")

    cols = [
        "niche", "city", "language_variant", "matched_keyword",
        "avg_monthly_searches", "competition",
        "low_top_of_page_bid_pln", "high_top_of_page_bid_pln", "estimated_cpc_pln",
        "max_lead_cost_pln", "tier",
    ]
    df = df[cols]
    df.to_excel(args.output, index=False)
    log.info("Done. Wrote %d rows to %s", len(df), args.output)


if __name__ == "__main__":
    main()

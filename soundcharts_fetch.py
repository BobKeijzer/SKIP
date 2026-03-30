#!/usr/bin/env python3

import os
import sys
import time
import requests
import pandas as pd
from datetime import datetime
from dotenv import load_dotenv

load_dotenv()

# ── Configuratie ──────────────────────────────────────────────────────────────
APP_ID  = os.environ["SOUNDCHARTS_APP_ID"]
API_KEY = os.environ["SOUNDCHARTS_API_KEY"]

EXCEL_IN  = "WW26 Artiesten sheets relevantie ads.xlsx"
EXCEL_OUT = f"output_{datetime.today().strftime('%Y%m%d')}.xlsx"

SANDBOX_EXCEL_IN  = "sandbox_input.xlsx"
SANDBOX_EXCEL_OUT = "sandbox_output.xlsx"

ARTIST_COL = "Artist"
NL    = "NL"
DELAY = 0.5

# Zet N op een getal om alleen de eerste N artiesten te verwerken, None = allemaal
N = None

# Sandbox mode: gebruikt Soundcharts testdata (Billie Eilish / Tones & I)
SANDBOX = False
# ─────────────────────────────────────────────────────────────────────────────

SANDBOX_APP_ID  = "soundcharts"
SANDBOX_API_KEY = "soundcharts"
BASE_URL = "https://customer.api.soundcharts.com"

COLUMNS = [
    "UUID", "SC Naam",
    "IG Total", "IG NL", "IG % NL",
    "Spotify Listeners", "Spotify NL", "Spotify % NL",
    "NL Rank Spotify", "Spotify Popularity",
    "Spotify Playlists", "SC Score",
]


def headers():
    if SANDBOX:
        return {"x-app-id": SANDBOX_APP_ID, "x-api-key": SANDBOX_API_KEY}
    return {"x-app-id": APP_ID, "x-api-key": API_KEY}


def api_get(endpoint, params=None, _retries=3):
    url = BASE_URL + endpoint
    for attempt in range(_retries):
        r = requests.get(url, headers=headers(), params=params, timeout=15)
        if r.status_code == 200:
            return r.json()
        if r.status_code == 429:
            err = r.json().get("errors", [{}])[0].get("key", "")
            if err == "quota":
                print(f"\n  ✗ Maandelijkse quota op. Stop.")
                sys.exit(1)
            wait = int(r.headers.get("x-ratelimit-reset", 60)) + 1
            print(f"    Rate limit — wacht {wait}s...")
            time.sleep(wait)
            continue
        print(f"    API {r.status_code}: {endpoint}")
        return {}
    return {}


def nl_from_country_plots(country_plots):
    for p in (country_plots or []):
        if p.get("countryCode", "").upper() == NL:
            return p.get("value")
    return None


def search_artist(name):
    if SANDBOX:
        sandbox_map = {
            "billie eilish": ("11e81bcc-9c1c-ce38-b96b-a0369fe50396", "Billie Eilish"),
            "tones and i":   ("ca22091a-3c00-11e9-974f-549f35141000", "Tones and I"),
            "tones & i":     ("ca22091a-3c00-11e9-974f-549f35141000", "Tones and I"),
        }
        match = sandbox_map.get(name.lower())
        if match:
            return match
        return None, None

    result = api_get(f"/api/v2/artist/search/{requests.utils.quote(name)}", {"limit": 5})
    items = result.get("items", [])
    if not items:
        return None, None
    return items[0].get("uuid"), items[0].get("name")


def get_ig_data(uuid):
    result = api_get(f"/api/v2/artist/{uuid}/audience/instagram", {"limit": 5})
    items = result.get("items", [])
    ig_total = items[-1].get("followerCount") if items else None

    local = api_get(f"/api/v2.37/artist/{uuid}/social/instagram/followers/", {"limit": 3})
    l_items = local.get("items", [])
    ig_nl = nl_from_country_plots(l_items[-1].get("countryPlots", [])) if l_items else None

    ig_pct = round(ig_nl / ig_total * 100, 2) if ig_total and ig_nl else None
    return ig_total, ig_nl, ig_pct


def get_spotify_data(uuid):
    listeners = api_get(f"/api/v2/artist/{uuid}/streaming/spotify/listening", {"limit": 5})
    l_items = listeners.get("items", [])
    sp_total = l_items[-1].get("value") if l_items else None

    local = api_get(f"/api/v2/artist/{uuid}/streaming/spotify", {"limit": 3})
    loc_items = local.get("items", [])
    sp_nl = nl_from_country_plots(loc_items[-1].get("countryPlots", [])) if loc_items else None

    sp_pct = round(sp_nl / sp_total * 100, 2) if sp_total and sp_nl else None

    charts = api_get(f"/api/v2/artist/{uuid}/charts/song/ranks/spotify", {"currentOnly": 1, "limit": 100})
    nl_rank = None
    for entry in charts.get("items", []):
        chart = entry.get("chart") or {}
        if chart.get("countryCode", "").upper() == NL:
            pos = entry.get("position")
            if pos is not None and (nl_rank is None or pos < nl_rank):
                nl_rank = pos

    pop = api_get(f"/api/v2/artist/{uuid}/popularity/spotify", {"limit": 5})
    p_items = pop.get("items", [])
    sp_pop = p_items[-1].get("value") if p_items else None

    pl = api_get(f"/api/v2/artist/{uuid}/playlist/reach/spotify", {"limit": 1})
    pl_items = pl.get("items", [])
    sp_playlists = pl_items[-1].get("playlistCount") if pl_items else None

    return sp_total, sp_nl, sp_pct, nl_rank, sp_pop, sp_playlists


def get_sc_score(uuid):
    result = api_get(f"/api/v2/artist/{uuid}/soundcharts/score", {"limit": 3})
    items = result.get("items", [])
    return items[-1].get("scScore") if items else None


def process_artist(name):
    data = {}

    print(f"    Zoeken: '{name}'")
    uuid, matched_name = search_artist(name)
    if not uuid:
        print(f"    ✗ Niet gevonden")
        return data

    data["UUID"]    = uuid
    data["SC Naam"] = matched_name
    print(f"    ✓ {matched_name} ({uuid})")

    print(f"    Instagram...")
    try:
        data["IG Total"], data["IG NL"], data["IG % NL"] = get_ig_data(uuid)
    except Exception as e:
        print(f"    ✗ {e}")
        data["IG Total"] = data["IG NL"] = data["IG % NL"] = None

    print(f"    Spotify...")
    try:
        (data["Spotify Listeners"], data["Spotify NL"], data["Spotify % NL"],
         data["NL Rank Spotify"], data["Spotify Popularity"], data["Spotify Playlists"]) = get_spotify_data(uuid)
    except Exception as e:
        print(f"    ✗ {e}")
        for k in ["Spotify Listeners", "Spotify NL", "Spotify % NL",
                  "NL Rank Spotify", "Spotify Popularity", "Spotify Playlists"]:
            data[k] = None

    print(f"    SC Score...")
    try:
        data["SC Score"] = get_sc_score(uuid)
    except Exception as e:
        print(f"    ✗ {e}")
        data["SC Score"] = None

    return data


def main():
    if SANDBOX:
        print("── SANDBOX MODE ──────────────────────────────────")
        excel_in  = SANDBOX_EXCEL_IN
        excel_out = SANDBOX_EXCEL_OUT
    else:
        excel_in  = EXCEL_IN
        excel_out = EXCEL_OUT

    # Herstart-logica: laad output als die al bestaat, anders input
    source = excel_out if os.path.exists(excel_out) else excel_in
    print(f"Laden: {source}")
    df = pd.read_excel(source)

    for col in COLUMNS:
        if col not in df.columns:
            df[col] = None

    artist_rows = [(i, row) for i, row in df.iterrows()
                   if pd.notna(row.get(ARTIST_COL)) and str(row.get(ARTIST_COL)).strip()]

    limit = N if N is not None else len(artist_rows)
    total = min(len(artist_rows), limit)

    done = 0
    for i, row in artist_rows:
        if done >= limit:
            break

        name = str(row.get(ARTIST_COL)).strip()
        done += 1

        existing_uuid = row.get("UUID")
        has_uuid = pd.notna(existing_uuid) and str(existing_uuid).strip() not in ("", "None", "nan")

        if has_uuid:
            print(f"[{done}/{total}] {name} — overslaan (UUID bekend)")
            continue

        print(f"\n[{done}/{total}] ── {name} ──────────────────────────")
        data = process_artist(name)

        for col, val in data.items():
            if col in df.columns:
                df.at[i, col] = val

        df.to_excel(excel_out, index=False)
        print(f"    → {excel_out}")

        time.sleep(DELAY)

    print(f"\n✓ Klaar: {excel_out}")


if __name__ == "__main__":
    main()

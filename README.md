# SKIP — Soundcharts Artist Fetcher

Haalt artiest data op via de Soundcharts API en schrijft naar een Excel bestand.

## Vereisten

- Python 3.9+

## Setup

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
# Vul je Soundcharts credentials in in .env
```

## Gebruik

Zet je artiestnamen in de `Artist` kolom van het input Excel bestand, pas `EXCEL_IN` aan in het script en run:

```bash
python soundcharts_fetch.py
```

Output wordt opgeslagen als nieuw bestand (`output_<datum>.xlsx`). Bij herstart worden artiesten met een al ingevulde UUID overgeslagen.

## Parameters (bovenin script)

| Parameter | Beschrijving |
|---|---|
| `EXCEL_IN` | Naam van het input Excel bestand |
| `N` | Aantal artiesten om te verwerken (`None` = allemaal) |
| `SANDBOX` | `True` = gebruik Soundcharts testdata (alleen Billie Eilish / Tones & I) |

## Kolommen output

| Kolom | Beschrijving |
|---|---|
| UUID, SC Naam | Soundcharts ID + gevonden naam |
| IG Total / NL / % NL | Instagram volgers globaal + Nederland |
| Spotify Listeners | Globale monthly listeners |
| Spotify NL / % NL | Nederlandse listeners + percentage |
| NL Rank Spotify | Beste positie in NL Spotify chart |
| Spotify Popularity | Spotify score 0–100 |
| Spotify Playlists | Aantal actieve playlists |
| SC Score | Soundcharts eigen score |

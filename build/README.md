# Rebuild

    python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
    # optional, needs network: Wikidata/Wikipedia lookups for portraits
    .venv/bin/python build/portraits.py data/femmes_BonneParole_1925.xlsx build/portraits.json
    # writes data.js (+ downloads any portrait not yet in portraits/_cache.json)
    .venv/bin/python build/build_data.py data/femmes_BonneParole_1925.xlsx build/portraits.json .

- Site gazetteer, women→site assignments and the "ce lieu pour elle" texts live in `build_data.py` (`site(...)`, `pin(...)`).
  Women known only at city level are pinned at the city centre with `vague: true` (hidden by default in the map); cities are in `VILLES`.
- `gcp.py` / `gcps.json`: control points for the 1924 Rand McNally Montreal plan (pixel coords in the full 8058×6613 IIIF image);
  `georef_montreal_1924.js` is the Allmaps annotation built from them (affine, ~90 m RMS).
- `gcp_paris.py` / `gcps_paris.json`: same for the 1925 *Plan commode de Paris* (Stanford, 17311×13396; affine, ~62 m RMS);
  `georef_paris_1925.js` is the annotation.

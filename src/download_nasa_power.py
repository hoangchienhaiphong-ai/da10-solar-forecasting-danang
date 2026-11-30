"""Download daily solar & meteorological data from NASA POWER API v2.10.5 for Da Nang and Hue.

Saves:
- Full raw API JSON response (preserving original metadata header)
- Extracted header JSON for direct inspection & Data Card citation
- Parsed daily CSV table
- SHA256SUMS.txt cryptographic integrity manifest
"""

from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any
import pandas as pd
import requests

PARAMETERS = [
    "ALLSKY_SFC_SW_DWN",
    "CLRSKY_SFC_SW_DWN",
    "TOA_SW_DWN",
    "T2M",
    "T2M_MAX",
    "T2M_MIN",
    "RH2M",
    "PS",
    "WS10M",
    "PRECTOTCORR",
    "CLOUD_AMT",
]

SITES = {
    "danang": {
        "name": "Da Nang, Vietnam",
        "latitude": 16.0544,
        "longitude": 108.2022,
        "start": "20150101",
        "end": "20251231",
    },
    "hue": {
        "name": "Hue, Vietnam (Zero-shot Spatial Transfer)",
        "latitude": 16.4637,
        "longitude": 107.5909,
        "start": "20240101",
        "end": "20251231",
    },
}

BASE_URL = "https://power.larc.nasa.gov/api/temporal/daily/point"


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def fetch_site(site_key: str, cfg: dict[str, Any], raw_dir: Path) -> list[Path]:
    params = {
        "parameters": ",".join(PARAMETERS),
        "community": "RE",
        "longitude": cfg["longitude"],
        "latitude": cfg["latitude"],
        "start": cfg["start"],
        "end": cfg["end"],
        "format": "JSON",
    }
    print(f"Downloading NASA POWER data for {cfg['name']} ({cfg['start']}-{cfg['end']})...")
    resp = requests.get(BASE_URL, params=params, timeout=90)
    resp.raise_for_status()
    payload = resp.json()

    raw_dir.mkdir(parents=True, exist_ok=True)
    prefix = f"nasa_power_{site_key}_{cfg['start']}_{cfg['end']}"

    raw_json_path = raw_dir / f"{prefix}_raw.json"
    raw_json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")

    header_block = {
        "type": payload.get("type"),
        "geometry": payload.get("geometry"),
        "header": payload.get("header"),
        "parameters_meta": payload.get("parameters"),
        "messages": payload.get("messages", []),
        "request_url": resp.url,
    }
    header_json_path = raw_dir / f"{prefix}_header.json"
    header_json_path.write_text(json.dumps(header_block, indent=2, ensure_ascii=False), encoding="utf-8")

    param_dict = payload["properties"]["parameter"]
    df = pd.DataFrame(param_dict)
    df.index.name = "date_str"
    df = df.reset_index()
    df["date"] = pd.to_datetime(df["date_str"], format="%Y%m%d")
    cols = ["date", "date_str"] + PARAMETERS
    df = df[cols].sort_values("date").reset_index(drop=True)

    fill_value = payload.get("header", {}).get("fill_value", -999.0)
    missing_counts = {col: int((df[col] == fill_value).sum()) for col in PARAMETERS}
    print(f"  -> Rows: {len(df)}, API version: {payload.get('header', {}).get('api', {}).get('version')}")
    print(f"  -> Missing ({fill_value}) counts: {missing_counts}")

    csv_path = raw_dir / f"{prefix}.csv"
    df.to_csv(csv_path, index=False, encoding="utf-8")
    return [raw_json_path, header_json_path, csv_path]


def main() -> None:
    root = Path(__file__).resolve().parents[1]
    raw_dir = root / "data" / "raw"
    generated_files: list[Path] = []
    for key, cfg in SITES.items():
        generated_files.extend(fetch_site(key, cfg, raw_dir))

    sha_lines = []
    for fpath in sorted(generated_files):
        digest = sha256_file(fpath)
        sha_lines.append(f"{digest}  {fpath.name}")

    sha_path = raw_dir / "SHA256SUMS.txt"
    sha_path.write_text("\n".join(sha_lines) + "\n", encoding="utf-8")
    print(f"Saved cryptographic checksums to {sha_path}")


if __name__ == "__main__":
    main()

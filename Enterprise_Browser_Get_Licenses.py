import json
import os
import requests
import pandas as pd
from typing import List, Dict, Optional
from datetime import datetime
from collections import deque
from pathlib import Path

# ----- CONFIG -----

tenant = input("\nTenant name: ")
api_key = input("API key: ")

tenant_url = f"https://{tenant}.goskope.com"


def clear_screen():
    os.system('cls' if os.name == 'nt' else 'clear')

def scim_header():
    return {
        "accept": "application/json",
        "Authorization": "Bearer " + api_key
    }

def api_header():
    return {
        "accept": "application/json",
        "Authorization": "Bearer " + api_key,
        "Content-Type": "application/json"
    }

def safe_request(method, url, headers=None, json=None, params=None, timeout=15):
    try:
        r = requests.request(method, url, headers=headers, json=json, params=params, timeout=timeout)
        return r
    except requests.exceptions.Timeout:
        print("\n[ERROR] Request timed out.")
    except requests.exceptions.ConnectionError:
        print("\n[ERROR] Connection error. Check your network or tenant URL.")
    except requests.exceptions.RequestException as e:
        print(f"\n[ERROR] Request failed: {e}")
    return None

def get_eb_licenses(xlsx_full_path: str, sheet_name: str = "licenses",limit: int = 1000,):
    xlsx_path = Path(xlsx_full_path)
    xlsx_path.parent.mkdir(parents=True, exist_ok=True)

    all_rows: list[dict] = []
    offset = 0

    while True:
        url = f"{tenant_url}/api/v2/nsbrowser/licenses?sortby=USER_ID&sortorder=ASC&offset={offset}&limit={limit}&licensestatus=NO_FILTER"

        r = safe_request("GET", url, headers=api_header())
        payload = r.json() or {}
        page = payload.get("licenses") or []

        all_rows.extend(page)

        if len(page) < limit:
            break

        offset += limit

    if all_rows:
        df = pd.DataFrame(all_rows).reindex(columns=["license", "userid"])
    else:
        df = pd.DataFrame(columns=["license", "userid"])

    with pd.ExcelWriter(xlsx_path, engine="openpyxl", mode="w") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
        print("\nCompleted successfully!")

    return str(xlsx_path)



if __name__ == "__main__":
    get_eb_licenses(input("\nFull spreadsheet path: "))
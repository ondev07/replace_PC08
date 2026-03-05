"""
get.py

Usage:
  python get.py [excel_path]

This script reads facility names from column C starting at row 4 of the
Excel file (default: "Danh sách cơ sở chưa có mã tài khoản 25-02-2026.xlsx").
For each facility name it queries the remote API to find `facilityCode` and
writes the found code into column B (same row) as text.

Token (Bearer) is read from file `token.txt` in the same folder or from
environment variable `BEARER_TOKEN`.

Output: the original file is updated in-place. A backup with suffix
".bak" will be created before writing.

"""
import os
import sys
import time
import json
import requests
from urllib.parse import quote_plus
from openpyxl import load_workbook

# Configuration
DEFAULT_EXCEL = "Danh sách cơ sở chưa có mã tài khoản 25-02-2026.xlsx"
TOKEN_FILE = "token.txt"
API_BASE = "https://ttch.csdlcbcs.vn/api/ttttch/admin/v1/api/facilities/search"
DEPARTMENT_CODE = "PC-79"
PROVINCE_CODE = "79"
COOKIE_OTS_SID = "5a73d4cdda335164af0d57d28c0859fc"

# Read token helper
def read_token():
    # 1) token.txt file
    if os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, "r", encoding="utf-8") as f:
            tok = f.read().strip()
            if tok:
                return tok
    # 2) environment variable
    tok = os.environ.get("BEARER_TOKEN")
    if tok:
        return tok.strip()
    raise RuntimeError("Bearer token not found. Put it in token.txt or set BEARER_TOKEN env var.")

# Try to extract facilityCode from nested JSON (first hit)
def find_facility_code(obj):
    if obj is None:
        return None
    if isinstance(obj, dict):
        if "facilityCode" in obj and obj["facilityCode"]:
            return obj["facilityCode"]
        for v in obj.values():
            res = find_facility_code(v)
            if res:
                return res
    elif isinstance(obj, list):
        for item in obj:
            res = find_facility_code(item)
            if res:
                return res
    return None

# Perform request; try GET first, if non-200 then try POST
def query_api(facility_name, token):
    headers = {
        "accept": "application/json",
        "accept-language": "vi,en;q=0.9,vi-VN;q=0.8",
        "content-type": "application/json",
        "authorization": f"Bearer {token}",
        "origin": "https://ttch.csdlcbcs.vn",
        "referer": "https://ttch.csdlcbcs.vn/facility/account-facility",
        "user-agent": "python-requests/1.0",
        # custom headers from curl (some may be ignored by server)
        "priority": "u=1, i",
        "property-id": "62906",
        "property-path-full": "VKO63UhBEw+t3kdZlx4EkxFekYQNQcfjO983cmGhx8rtAm2gLFLLltlBp1sAr8eSCjivrKoYb0e7fwseeaQ8vg==",
    }
    cookies = {"ots_sid": COOKIE_OTS_SID}

    params = {
        "departmentCodes": DEPARTMENT_CODE,
        "facilityName": facility_name,
        "provinceCode": PROVINCE_CODE,
    }

    # Try GET
    try:
        resp = requests.get(API_BASE, headers=headers, params=params, cookies=cookies, timeout=15)
    except Exception as e:
        # fallback to POST
        resp = None
    if resp is not None and resp.status_code == 200:
        try:
            return resp.json()
        except Exception:
            return None
    # Try POST with same query string and empty body as in the curl
    try:
        url_with_qs = API_BASE + "?" + "&".join(f"{k}={quote_plus(str(v))}" for k, v in params.items())
        resp2 = requests.post(url_with_qs, headers=headers, cookies=cookies, json=[], timeout=20)
        if resp2.status_code == 200:
            try:
                return resp2.json()
            except Exception:
                return None
        else:
            # return raw text for debugging
            return {"_error_status": resp2.status_code, "_text": resp2.text}
    except Exception as e:
        return {"_exception": str(e)}


def main():
    excel_path = sys.argv[1] if len(sys.argv) > 1 else DEFAULT_EXCEL
    if not os.path.exists(excel_path):
        print(f"Excel file not found: {excel_path}")
        sys.exit(1)

    token = read_token()
    print("Using token from token.txt or BEARER_TOKEN env")

    wb = load_workbook(excel_path)
    sheet = wb.active

    # backup
    bak_path = excel_path + ".bak"
    if not os.path.exists(bak_path):
        wb.save(bak_path)

    start_row = 4
    col_name = 3  # C
    col_target = 2  # B

    row = start_row
    updated = 0
    failed = 0
    details = []

    while True:
        cell = sheet.cell(row=row, column=col_name)
        name = cell.value
        if name is None or str(name).strip() == "":
            break
        name_str = str(name).strip()
        print(f"Row {row}: querying for '{name_str}'")

        resp = query_api(name_str, token)
        facility_code = find_facility_code(resp)
        if facility_code:
            # write as text
            target_cell = sheet.cell(row=row, column=col_target)
            target_cell.value = str(facility_code)
            # set number_format to text to preserve leading zeros etc.
            target_cell.number_format = '@'
            updated += 1
            details.append((row, name_str, facility_code))
            print(f"  -> found facilityCode: {facility_code}")
        else:
            failed += 1
            details.append((row, name_str, None))
            print(f"  -> not found (response: {json.dumps(resp) if isinstance(resp, (dict,list)) else str(resp)})")

        row += 1
        time.sleep(0.25)  # small delay to be polite

    # save workbook (overwrite)
    wb.save(excel_path)
    print("Done.")
    print(f"Updated: {updated}, Failed: {failed}")
    # optional print details summary
    for r, n, code in details:
        print(f"{r}: {n} -> {code}")

if __name__ == '__main__':
    main()

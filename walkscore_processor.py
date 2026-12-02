"""Walk Score processing module for Azure Functions.

This module contains business logic only. Import and call ``main()`` from
``function_app.py``. It:
1. Loads building records from RUNTIME_BUILDINGS_JSON.
2. Geocodes US addresses using the US Census Geocoder, then Nominatim.
3. Retrieves Walk, Transit, and Bike scores from Walk Score.
4. Creates an Excel workbook in memory.
5. Uploads the workbook to SharePoint through Microsoft Graph.

Required Function App settings:
    SP_TENANT_ID
    SP_CLIENT_ID
    SP_CLIENT_SECRET
    WALKSCORE_API_KEY
    CONTACT_EMAIL
    RUNTIME_BUILDINGS_JSON

Optional Function App settings:
    SHAREPOINT_HOST
    SHAREPOINT_SITE_PATH
    SHAREPOINT_FOLDER
    OUTPUT_FILE_PREFIX
    SAVE_AFTER_ROWS
    REQUEST_DELAY_SECONDS
    NOMINATIM_DELAY_SECONDS
    MAX_RETRIES
    REQUEST_TIMEOUT_SECONDS
    SHAREPOINT_TIMEOUT_SECONDS
    INCLUDE_TRANSIT_SCORE
    INCLUDE_BIKE_SCORE
"""

from __future__ import annotations

import io
import json
import logging
import os
import time
from datetime import datetime, timezone
from typing import Any
from urllib.parse import quote

import pandas as pd
import requests
from msal import ConfidentialClientApplication


# -----------------------------------------------------------------------------
# Configuration
# -----------------------------------------------------------------------------

def _get_bool_setting(name: str, default: bool) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "y", "on"}


def _get_int_setting(name: str, default: int) -> int:
    value = os.getenv(name)
    if value is None or not value.strip():
        return default
    try:
        return int(value)
    except ValueError as exc:
        raise ValueError(f"{name} must be an integer.") from exc


def _get_float_setting(name: str, default: float) -> float:
    value = os.getenv(name)
    if value is None or not value.strip():
        return default
    try:
        return float(value)
    except ValueError as exc:
        raise ValueError(f"{name} must be numeric.") from exc


SHAREPOINT_HOST = "mckessoncorp.sharepoint.com"
SHAREPOINT_SITE_PATH = "/sites/GRPEnvironmentalResponsibility"
SHAREPOINT_FOLDER = "General/Green Building Standards/GBS AI Agent Reference Files/AgentFiles"
OUTPUT_FILE_PREFIX = "buildings_with_walkscore"

TENANT_ID = os.environ["Tenant_ID"]
CLIENT_ID = os.environ["Client_ID"]
CLIENT_SECRET = os.environ["Client_Secret"]
WALK_SCORE_API_KEY = '1b529d4cc6a1393991bcbabf15039262'
CONTACT_EMAIL = "rahul.kapil@mckesson.com"

SAVE_AFTER_ROWS = 10
REQUEST_DELAY_SECONDS = 0.25
NOMINATIM_DELAY_SECONDS = 1.1
MAX_RETRIES = 3
REQUEST_TIMEOUT_SECONDS = 30
SHAREPOINT_TIMEOUT_SECONDS = 180
INCLUDE_TRANSIT_SCORE = True
INCLUDE_BIKE_SCORE = True

WALK_SCORE_URL = "https://api.walkscore.com/score"
CENSUS_GEOCODER_URL = (
    "https://geocoding.geo.census.gov/geocoder/locations/onelineaddress"
)
NOMINATIM_URL = "https://nominatim.openstreetmap.org/search"
USER_AGENT = f"BuildingWalkScoreBulkProcessor/4.0 ({CONTACT_EMAIL})"

FINAL_OUTPUT_COLUMNS = [
    "MRE Building ID",
    "System Building GUID",
    "System Building Status",
    "Building Name",
    "Address 1",
    "City",
    "State / Province",
    "Zip Code",
    "Country",
    "Walk Score API Status",
    "Walk Score",
    "Walk Score Description",
    "Transit Score",
    "Transit Description",
    "Transit Summary",
    "Bike Score",
    "Bike Description",
    "Walk Score Updated",
    "Walk Score Link",
    "Walk Score Snapped Latitude",
    "Walk Score Snapped Longitude",
    "Processing Status",
    "Processing Error",
]

INTERNAL_COLUMNS: dict[str, Any] = {
    "Full Address": "",
    "Geocoded Address": "",
    "Geocode Source": "",
    "Geocode Strategy": "",
    "Latitude": None,
    "Longitude": None,
    "Walk Score API Status": None,
    "Walk Score": None,
    "Walk Score Description": "",
    "Transit Score": None,
    "Transit Description": "",
    "Transit Summary": "",
    "Bike Score": None,
    "Bike Description": "",
    "Walk Score Updated": "",
    "Walk Score Link": "",
    "Walk Score Snapped Latitude": None,
    "Walk Score Snapped Longitude": None,
    "Processing Status": "",
    "Processing Error": "",
}

REQUIRED_INPUT_COLUMNS = [
    "MRE Building ID",
    "Address 1",
    "City",
    "State / Province",
    "Zip Code",
    "Country",
]


# -----------------------------------------------------------------------------
# Runtime input and validation
# -----------------------------------------------------------------------------

def validate_configuration() -> None:
    required_settings = {
        "SP_TENANT_ID": TENANT_ID,
        "SP_CLIENT_ID": CLIENT_ID,
        "SP_CLIENT_SECRET": CLIENT_SECRET,
        "WALKSCORE_API_KEY": WALK_SCORE_API_KEY,
        "CONTACT_EMAIL": CONTACT_EMAIL,
    }
    missing = [name for name, value in required_settings.items() if not value]
    if missing:
        raise ValueError("Missing Function App settings: " + ", ".join(missing))

    if not SHAREPOINT_HOST:
        raise ValueError("SHAREPOINT_HOST cannot be empty.")
    if not SHAREPOINT_SITE_PATH.startswith("/"):
        raise ValueError("SHAREPOINT_SITE_PATH must start with '/'.")
    if not SHAREPOINT_FOLDER:
        raise ValueError("SHAREPOINT_FOLDER cannot be empty.")
    if SAVE_AFTER_ROWS < 1:
        raise ValueError("SAVE_AFTER_ROWS must be at least 1.")
    if MAX_RETRIES < 1:
        raise ValueError("MAX_RETRIES must be at least 1.")


# def get_runtime_buildings() -> list[dict[str, Any]]:
#     raw_json = os.getenv("RUNTIME_BUILDINGS_JSON", "").strip()
#     if not raw_json:
#         raise ValueError("RUNTIME_BUILDINGS_JSON is empty or missing.")

#     try:
#         records = json.loads(raw_json)
#     except json.JSONDecodeError as exc:
#         raise ValueError(f"RUNTIME_BUILDINGS_JSON contains invalid JSON: {exc}") from exc

#     if not isinstance(records, list):
#         raise ValueError("RUNTIME_BUILDINGS_JSON must be a JSON array.")
#     if not records:
#         raise ValueError("RUNTIME_BUILDINGS_JSON must contain at least one building.")
#     if not all(isinstance(record, dict) for record in records):
#         raise ValueError("Every RUNTIME_BUILDINGS_JSON array item must be an object.")

#     return records


def clean_value(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    text = str(value).strip()
    if text.lower() in {"nan", "none", "null"}:
        return ""
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def make_dataframe(records: list[dict[str, Any]]) -> pd.DataFrame:
    df = pd.DataFrame.from_records(records)
    df.columns = [str(column).strip() for column in df.columns]

    missing = [column for column in REQUIRED_INPUT_COLUMNS if column not in df.columns]
    if missing:
        raise ValueError("Runtime records are missing fields: " + ", ".join(missing))

    optional_defaults = {
        "System Building GUID": "",
        "System Building Status": "",
        "Building Name": "",
    }
    for column, default in optional_defaults.items():
        if column not in df.columns:
            df[column] = default

    for column, default in INTERNAL_COLUMNS.items():
        if column not in df.columns:
            df[column] = default

    return df


def build_full_address(row: pd.Series) -> str:
    parts = [
        clean_value(row.get("Address 1")),
        clean_value(row.get("City")),
        clean_value(row.get("State / Province")),
        clean_value(row.get("Zip Code")),
        clean_value(row.get("Country")),
    ]
    return ", ".join(part for part in parts if part)


def build_us_address(row: pd.Series) -> str:
    parts = [
        clean_value(row.get("Address 1")),
        clean_value(row.get("City")),
        clean_value(row.get("State / Province")),
        clean_value(row.get("Zip Code")),
    ]
    return ", ".join(part for part in parts if part)


def build_city_state_zip(row: pd.Series) -> str:
    parts = [
        clean_value(row.get("City")),
        clean_value(row.get("State / Province")),
        clean_value(row.get("Zip Code")),
    ]
    return ", ".join(part for part in parts if part)


# -----------------------------------------------------------------------------
# Microsoft Graph / SharePoint
# -----------------------------------------------------------------------------

class SharePointGraphClient:
    def __init__(self, tenant_id: str, client_id: str, client_secret: str) -> None:
        authority = f"https://login.microsoftonline.com/{tenant_id}"
        self.app = ConfidentialClientApplication(
            client_id=client_id,
            authority=authority,
            client_credential=client_secret,
        )
        self.site_id: str | None = None
        self.drive_id: str | None = None

    def get_token(self) -> str:
        result = self.app.acquire_token_silent(
            scopes=["https://graph.microsoft.com/.default"],
            account=None,
        )
        if not result:
            result = self.app.acquire_token_for_client(
                scopes=["https://graph.microsoft.com/.default"]
            )

        token = result.get("access_token")
        if not token:
            raise RuntimeError(
                "Graph authentication failed: "
                f"{result.get('error', 'unknown_error')} - "
                f"{result.get('error_description', 'No description')}"
            )
        return token

    def headers(self, content_type: str | None = None) -> dict[str, str]:
        headers = {
            "Authorization": f"Bearer {self.get_token()}",
            "Accept": "application/json",
        }
        if content_type:
            headers["Content-Type"] = content_type
        return headers

    @staticmethod
    def _raise_graph_error(response: requests.Response, operation: str) -> None:
        if not response.ok:
            raise RuntimeError(
                f"{operation} failed. HTTP {response.status_code}: "
                f"{response.text[:2000]}"
            )

    def initialize(self) -> None:
        site_url = (
            "https://graph.microsoft.com/v1.0/sites/"
            f"{SHAREPOINT_HOST}:{quote(SHAREPOINT_SITE_PATH, safe='/')}"
        )
        response = requests.get(
            site_url,
            headers=self.headers(),
            timeout=SHAREPOINT_TIMEOUT_SECONDS,
        )
        self._raise_graph_error(response, "SharePoint site lookup")
        site = response.json()
        self.site_id = site["id"]
        logging.info("SharePoint site found: %s", site.get("displayName", ""))

        drive_url = f"https://graph.microsoft.com/v1.0/sites/{self.site_id}/drive"
        response = requests.get(
            drive_url,
            headers=self.headers(),
            timeout=SHAREPOINT_TIMEOUT_SECONDS,
        )
        self._raise_graph_error(response, "SharePoint drive lookup")
        drive = response.json()
        self.drive_id = drive["id"]
        logging.info("SharePoint library found: %s", drive.get("name", ""))

        folder_url = (
            "https://graph.microsoft.com/v1.0/"
            f"drives/{self.drive_id}/root:/{quote(SHAREPOINT_FOLDER, safe='/')}"
        )
        response = requests.get(
            folder_url,
            headers=self.headers(),
            timeout=SHAREPOINT_TIMEOUT_SECONDS,
        )
        if response.status_code == 404:
            raise FileNotFoundError(
                f"SharePoint folder was not found: {SHAREPOINT_FOLDER}"
            )
        self._raise_graph_error(response, "SharePoint folder validation")
        item = response.json()
        if "folder" not in item:
            raise RuntimeError(f"SharePoint path is not a folder: {SHAREPOINT_FOLDER}")
        logging.info("SharePoint folder found: %s", item.get("webUrl", ""))

    def save_dataframe(self, df: pd.DataFrame, output_file_name: str) -> dict[str, Any]:
        if not self.drive_id:
            raise RuntimeError("SharePoint client is not initialized.")

        content = create_excel_bytes(df)
        relative_path = f"{SHAREPOINT_FOLDER}/{output_file_name}"
        encoded_path = quote(relative_path, safe="/")
        url = (
            "https://graph.microsoft.com/v1.0/"
            f"drives/{self.drive_id}/root:/{encoded_path}:/content"
        )
        content_type = (
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
        response = requests.put(
            url,
            headers=self.headers(content_type),
            data=content,
            timeout=SHAREPOINT_TIMEOUT_SECONDS,
        )
        self._raise_graph_error(response, "SharePoint file upload")
        return response.json()


# -----------------------------------------------------------------------------
# Geocoding
# -----------------------------------------------------------------------------

def failed_geocode(source: str, error: str, matched_address: str | None = None) -> dict[str, Any]:
    return {
        "success": False,
        "latitude": None,
        "longitude": None,
        "matched_address": matched_address,
        "source": source,
        "error": error,
    }


def geocode_census(address: str, session: requests.Session) -> dict[str, Any]:
    params = {
        "address": address,
        "benchmark": "Public_AR_Current",
        "format": "json",
    }
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = session.get(
                CENSUS_GEOCODER_URL,
                params=params,
                timeout=REQUEST_TIMEOUT_SECONDS,
            )
            response.raise_for_status()
            matches = response.json().get("result", {}).get("addressMatches", [])
            if not matches:
                return failed_geocode("census", "No Census match")

            match = matches[0]
            coordinates = match.get("coordinates", {})
            latitude = coordinates.get("y")
            longitude = coordinates.get("x")
            if latitude is None or longitude is None:
                return failed_geocode(
                    "census",
                    "Census returned no coordinates",
                    match.get("matchedAddress"),
                )
            return {
                "success": True,
                "latitude": latitude,
                "longitude": longitude,
                "matched_address": match.get("matchedAddress"),
                "source": "census",
                "error": None,
            }
        except (requests.RequestException, ValueError) as error:
            if attempt == MAX_RETRIES:
                return failed_geocode("census", f"Census error: {error}")
            time.sleep(2**attempt)

    return failed_geocode("census", "Unknown Census error")


def geocode_nominatim(address: str, session: requests.Session) -> dict[str, Any]:
    params = {
        "q": address,
        "format": "json",
        "countrycodes": "us",
        "limit": 1,
    }
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = session.get(
                NOMINATIM_URL,
                params=params,
                headers={"User-Agent": USER_AGENT},
                timeout=REQUEST_TIMEOUT_SECONDS,
            )
            response.raise_for_status()
            data = response.json()
            if not data:
                return failed_geocode("nominatim", "No Nominatim match")

            first = data[0]
            return {
                "success": True,
                "latitude": float(first["lat"]),
                "longitude": float(first["lon"]),
                "matched_address": first.get("display_name"),
                "source": "nominatim",
                "error": None,
            }
        except (requests.RequestException, ValueError, KeyError) as error:
            if attempt == MAX_RETRIES:
                return failed_geocode("nominatim", f"Nominatim error: {error}")
            time.sleep(2**attempt)
        finally:
            time.sleep(NOMINATIM_DELAY_SECONDS)

    return failed_geocode("nominatim", "Unknown Nominatim error")


def geocode_smart(row: pd.Series, session: requests.Session) -> dict[str, Any]:
    us_address = build_us_address(row)
    full_address = build_full_address(row)
    coarse_address = build_city_state_zip(row)
    attempts: list[str] = []

    census_addresses = [us_address]
    if full_address and full_address != us_address:
        census_addresses.append(full_address)

    for address in census_addresses:
        if not address:
            continue
        result = geocode_census(address, session)
        attempts.append(f"census('{address}')={result['error'] or 'OK'}")
        if result["success"]:
            result["strategy"] = f"census:{address}"
            result["attempts"] = " | ".join(attempts)
            return result

    if us_address:
        result = geocode_nominatim(us_address, session)
        attempts.append(f"nominatim('{us_address}')={result['error'] or 'OK'}")
        if result["success"]:
            result["strategy"] = f"nominatim:{us_address}"
            result["attempts"] = " | ".join(attempts)
            return result

    if coarse_address and coarse_address != us_address:
        result = geocode_nominatim(coarse_address, session)
        attempts.append(f"nominatim('{coarse_address}')={result['error'] or 'OK'}")
        if result["success"]:
            result["strategy"] = f"nominatim-coarse:{coarse_address}"
            result["attempts"] = " | ".join(attempts)
            return result

    return {
        "success": False,
        "latitude": None,
        "longitude": None,
        "matched_address": None,
        "source": "none",
        "strategy": "all failed",
        "attempts": " | ".join(attempts),
        "error": "No geocoding match from any provider",
    }


# -----------------------------------------------------------------------------
# Walk Score
# -----------------------------------------------------------------------------

def empty_score_result(status: int | None, error: str) -> dict[str, Any]:
    return {
        "success": False,
        "api_status": status,
        "walk_score": None,
        "walk_description": None,
        "transit_score": None,
        "transit_description": None,
        "transit_summary": None,
        "bike_score": None,
        "bike_description": None,
        "walkscore_updated": None,
        "walkscore_link": None,
        "snapped_latitude": None,
        "snapped_longitude": None,
        "error": error,
    }


def get_walk_score(
    address: str,
    latitude: float,
    longitude: float,
    session: requests.Session,
) -> dict[str, Any]:
    params: dict[str, Any] = {
        "format": "json",
        "address": address,
        "lat": latitude,
        "lon": longitude,
        "wsapikey": WALK_SCORE_API_KEY,
    }
    if INCLUDE_TRANSIT_SCORE:
        params["transit"] = 1
    if INCLUDE_BIKE_SCORE:
        params["bike"] = 1

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            response = session.get(
                WALK_SCORE_URL,
                params=params,
                timeout=REQUEST_TIMEOUT_SECONDS,
            )
            try:
                data = response.json()
            except ValueError:
                data = {}

            status = data.get("status")
            if status == 1:
                transit = data.get("transit") or {}
                bike = data.get("bike") or {}
                return {
                    "success": True,
                    "api_status": status,
                    "walk_score": data.get("walkscore"),
                    "walk_description": data.get("description"),
                    "transit_score": transit.get("score"),
                    "transit_description": transit.get("description"),
                    "transit_summary": transit.get("summary"),
                    "bike_score": bike.get("score"),
                    "bike_description": bike.get("description"),
                    "walkscore_updated": data.get("updated"),
                    "walkscore_link": data.get("ws_link"),
                    "snapped_latitude": data.get("snapped_lat"),
                    "snapped_longitude": data.get("snapped_lon"),
                    "error": None,
                }

            messages = {
                2: "Score is being calculated and is not currently available",
                30: "Invalid latitude or longitude",
                40: "Invalid Walk Score API key",
                41: "Daily Walk Score API quota exceeded",
                42: "IP address blocked by Walk Score",
            }
            if status in messages:
                return empty_score_result(status, messages[status])

            if response.status_code >= 500 and attempt < MAX_RETRIES:
                time.sleep(2**attempt)
                continue

            return empty_score_result(
                status,
                f"Walk Score request failed. HTTP {response.status_code}: "
                f"{response.text[:500]}",
            )
        except requests.RequestException as error:
            if attempt == MAX_RETRIES:
                return empty_score_result(None, f"Walk Score request error: {error}")
            time.sleep(2**attempt)

    return empty_score_result(None, "Unknown Walk Score error")


# -----------------------------------------------------------------------------
# Excel
# -----------------------------------------------------------------------------

def create_excel_bytes(df: pd.DataFrame) -> bytes:
    output_df = df.copy()
    for column in FINAL_OUTPUT_COLUMNS:
        if column not in output_df.columns:
            output_df[column] = ""
    output_df = output_df[FINAL_OUTPUT_COLUMNS]

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        output_df.to_excel(writer, index=False, sheet_name="Walk Score Results")
        worksheet = writer.sheets["Walk Score Results"]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

        for cells in worksheet.columns:
            letter = cells[0].column_letter
            width = max(
                (len(str(cell.value)) for cell in cells if cell.value is not None),
                default=0,
            )
            worksheet.column_dimensions[letter].width = min(width + 2, 50)

    buffer.seek(0)
    return buffer.getvalue()


# -----------------------------------------------------------------------------
# Main orchestration
# -----------------------------------------------------------------------------

def main() -> dict[str, Any]:
    validate_configuration()
    records = [
        {
            "MRE Building ID": "USCARV01",
            "System Building GUID": "",
            "System Building Status": "Active",
            "Building Name": "Roseville Building",
            "Address 1": "601 Ivy Gateway",
            "City": "Roseville",
            "State / Province": "CA",
            "Zip Code": "95678",
            "Country": "United States"
        }
    ]
    df = make_dataframe(records)

    run_timestamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    output_file_name = f"{OUTPUT_FILE_PREFIX}_{run_timestamp}.xlsx"

    logging.info("Authenticating with Microsoft Graph.")
    sharepoint = SharePointGraphClient(TENANT_ID, CLIENT_ID, CLIENT_SECRET)
    sharepoint.initialize()

    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})

    processed_since_save = 0
    total_rows = len(df)
    completed_rows = 0
    failed_rows = 0
    skipped_rows = 0
    quota_exceeded = False
    item: dict[str, Any] | None = None

    logging.info("Runtime building records: %s", total_rows)
    logging.info(
        "SharePoint output: %s/%s", SHAREPOINT_FOLDER, output_file_name
    )

    for index, row in df.iterrows():
        building_id = clean_value(row.get("MRE Building ID"))

        if not building_id or building_id.lower().startswith("building hierarchy:"):
            df.at[index, "Processing Status"] = "Skipped"
            df.at[index, "Processing Error"] = "Hierarchy or blank record"
            processed_since_save += 1
            skipped_rows += 1
        else:
            full_address = build_full_address(row)
            df.at[index, "Full Address"] = full_address

            if not build_us_address(row):
                df.at[index, "Processing Status"] = "Failed"
                df.at[index, "Processing Error"] = "Address fields are empty"
                processed_since_save += 1
                failed_rows += 1
            else:
                logging.info(
                    "[%s/%s] %s: %s",
                    index + 1,
                    total_rows,
                    building_id,
                    full_address,
                )

                geocode_result = geocode_smart(row, session)
                df.at[index, "Geocode Source"] = geocode_result.get("source", "")
                df.at[index, "Geocode Strategy"] = geocode_result.get("strategy", "")

                if not geocode_result["success"]:
                    df.at[index, "Processing Status"] = "Geocoding Failed"
                    df.at[index, "Processing Error"] = geocode_result["error"]
                    processed_since_save += 1
                    failed_rows += 1
                else:
                    latitude = geocode_result["latitude"]
                    longitude = geocode_result["longitude"]
                    df.at[index, "Geocoded Address"] = geocode_result.get(
                        "matched_address", ""
                    )
                    df.at[index, "Latitude"] = latitude
                    df.at[index, "Longitude"] = longitude

                    score = get_walk_score(
                        full_address, latitude, longitude, session
                    )
                    mapping = {
                        "Walk Score API Status": "api_status",
                        "Walk Score": "walk_score",
                        "Walk Score Description": "walk_description",
                        "Transit Score": "transit_score",
                        "Transit Description": "transit_description",
                        "Transit Summary": "transit_summary",
                        "Bike Score": "bike_score",
                        "Bike Description": "bike_description",
                        "Walk Score Updated": "walkscore_updated",
                        "Walk Score Link": "walkscore_link",
                        "Walk Score Snapped Latitude": "snapped_latitude",
                        "Walk Score Snapped Longitude": "snapped_longitude",
                    }
                    for dataframe_column, result_key in mapping.items():
                        df.at[index, dataframe_column] = score[result_key]

                    if score["success"]:
                        df.at[index, "Processing Status"] = "Completed"
                        df.at[index, "Processing Error"] = ""
                        completed_rows += 1
                    else:
                        df.at[index, "Processing Status"] = "Walk Score Failed"
                        df.at[index, "Processing Error"] = score["error"]
                        failed_rows += 1

                    processed_since_save += 1

                    if score["api_status"] == 41:
                        item = sharepoint.save_dataframe(df, output_file_name)
                        logging.warning(
                            "Daily Walk Score quota exceeded. Progress saved to %s",
                            item.get("webUrl", ""),
                        )
                        quota_exceeded = True
                        break

        if processed_since_save >= SAVE_AFTER_ROWS:
            item = sharepoint.save_dataframe(df, output_file_name)
            logging.info("Checkpoint saved: %s", item.get("webUrl", ""))
            processed_since_save = 0

        time.sleep(REQUEST_DELAY_SECONDS)

    if not quota_exceeded:
        item = sharepoint.save_dataframe(df, output_file_name)
        logging.info("Processing completed successfully.")
        logging.info("SharePoint file: %s", item.get("webUrl", ""))

    return {
        "status": "quota_exceeded" if quota_exceeded else "completed",
        "total_rows": total_rows,
        "completed_rows": completed_rows,
        "failed_rows": failed_rows,
        "skipped_rows": skipped_rows,
        "output_file_name": output_file_name,
        "sharepoint_url": item.get("webUrl", "") if item else "",
    }

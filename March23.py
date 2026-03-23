
# #!/usr/bin/env python3
"""
new_milestones.py
Full script: fetch shipments from CargoWise XML API, parse shipments,
extract milestones (including Discharged handling), build milestones_new for
SEA/AIR service-levels (DTD, PTD, DTP, PTP) and insert/update per-container records into MySQL.

Industry-standard behavior:
- plannedDate present for Sailed (currentETD), Arrived (currentETA), Delivered (ETA + buffer)
- All milestone objects always include 'plannedDate' and 'delay' (null when not applicable)
- Delay computed only when both plannedDate and actualDate exist
- No "Expected..." milestone names added

Updates applied:
- SEA Discharged plannedDate = Arrived.actualDate (if present) and delay computed
- AIR Delivered delay computed when planned & actual exist
- SEA PTP implemented (reuses PTD behavior but allows Delivered to be missing)
"""

import os
import json
import pandas as pd
import requests
import xmltodict
import mysql.connector
from dotenv import load_dotenv
from datetime import datetime, timezone, timedelta
from requests.auth import HTTPBasicAuth
from typing import Any, Dict, List, Optional
import traceback


# ---------------------------
# Load environment variables
# ---------------------------
# load_dotenv()
ENV_PATH = "/home/ubuntu/python_scripts/.env"
load_dotenv(ENV_PATH)
EXCEL_FILE = os.getenv("EXCEL_FILE")
# API_URL_TEST = "https://eadaptor-prod.glweststardubai.com/eAdaptor"

API_URL_TEST = "https://svctr2-cw.glweststardubai.com/Services/eAdaptor"

# DB_CONFIG = {
#     "host": "localhost",
#     "user": "root",
#     "password": "ash@Compunnel09",
#     "database": "cargostar",
# }

DB_CONFIG = {
    "host": "lvs-cs-dbinstance.cudbkwnfwh2s.us-east-1.rds.amazonaws.com",
    "user": "lvsuat",
    "password": "RFf7UVSa6^m3",
    "database": "lvs_uat_db",
}

HEADERS = {
    "clientId": os.getenv("CW_CLIENT_ID", "vin-web-01"),
    "clientSecret": os.getenv("CW_CLIENT_SECRET", "wwLAlK8yAZTnMdLI7g0BNIS40atQISyqws5FMDnSXtQ"),
    "Origin": os.getenv("CW_ORIGIN", "prod.origin.custom"),
    "Content-Type": "application/xml",
}

USERNAME = os.getenv("CW_USERNAME", "GWSTestEadaptor")
PASSWORD = os.getenv("CW_PASSWORD", "eLgYSYicWzALODRjvXvKyd8S")

HEADERS1 = {
    "Content-Type": "application/xml"
}

DEBUG = os.getenv("DEBUG", "False").lower() in ("1", "true", "yes")

# ---------------------------
# Safe helpers
# ---------------------------
def safe_dict(obj: Any) -> Dict:
    return obj if isinstance(obj, dict) else {}

def safe_list(obj: Any) -> List:
    if obj is None:
        return []
    if isinstance(obj, list):
        return obj
    return [obj]

def safe_text(obj: Any) -> Optional[str]:
    if obj is None:
        return None
    if isinstance(obj, dict):
        return None
    if isinstance(obj, list):
        try:
            return ",".join(str(x) for x in obj if x is not None)
        except Exception:
            return None
    s = str(obj).strip()
    return s if s != "" else None

def dump_json(obj: Any) -> Optional[str]:
    try:
        return json.dumps(obj, default=str) if obj is not None else None
    except Exception:
        try:
            return json.dumps(safe_dict(obj))
        except Exception:
            return None

def get_value(d: Dict, path: List[str]) -> Optional[str]:
    """Get nested value from dict `d` following path list, return safe_text or None."""
    try:
        for key in path:
            if isinstance(d, dict):
                d = d.get(key)
            else:
                return None
        return safe_text(d)
    except Exception:
        return None

def first_non_null(*args):
    for a in args:
        if a not in (None, "", []):
            return a
    return None

def format_port(port_obj: Any) -> Optional[str]:
    port = safe_dict(port_obj)
    name = safe_text(port.get("Name")) or safe_text(port.get("PortName"))
    code = safe_text(port.get("Code")) or safe_text(port.get("UNLocode"))
    if name and code:
        return f"{name}({code})"
    elif name:
        return name
    elif code:
        return f"({code})"
    return None

def format_address(addr_obj: Any) -> Optional[str]:
    addr = safe_dict(addr_obj)
    parts = [
        safe_text(addr.get("CompanyName")),
        safe_text(addr.get("Address1")),
        safe_text(addr.get("Address2")),
        safe_text(addr.get("City")),
        safe_text(addr.get("State")),
        safe_text(addr.get("Country")),
    ]
    parts = [p for p in parts if p]
    return ", ".join(parts) if parts else None


def fetch_documents_for_shipment(shipment_id: str) -> str:

    xml_payload = build_documents_xml(shipment_id)

    try:
        response = requests.post(
            API_URL_TEST,
            headers=HEADERS1,
            data=xml_payload,
            timeout=60,
            verify=False,
            auth=HTTPBasicAuth(USERNAME, PASSWORD)
        )

        response.raise_for_status()

        data = xmltodict.parse(response.text)

        doc_collection = (
            data.get("UniversalResponse", {})
            .get("Data", {})
            .get("UniversalEvent", {})
            .get("Event", {})
            .get("AttachedDocumentCollection", {})
        )

        if not doc_collection:
            return json.dumps([])

        docs = doc_collection.get("AttachedDocument", [])

        if isinstance(docs, dict):
            docs = [docs]

        formatted_docs = []

        for doc in docs:
            formatted_docs.append({
                "FileName": doc.get("FileName"),
                "Type": doc.get("Type", {}),
                "DocumentID": doc.get("DocumentID"),
                "FileSizeInBytes": doc.get("FileSizeInBytes"),
                "IsPublished": doc.get("IsPublished"),
                "SaveDateUTC": doc.get("SaveDateUTC"),
                "SavedBy": doc.get("SavedBy", {}),
            })

        return json.dumps(formatted_docs)

    except Exception as e:
        print(f"❌ Error fetching documents for {shipment_id}: {e}")
        return json.dumps([])


def update_shipment(shipment_id: str):
    try:
        print(f"\n🚀 Updating shipment from cron: {shipment_id}")

        xml_payload = build_shipment_xml(shipment_id)

        # response = requests.post(
        #     API_URL_TEST,
        #     headers=HEADERS,
        #     data=xml_payload,
        #     timeout=60,
        #     verify=False,
        #     # auth=HTTPBasicAuth(USERNAME, PASSWORD)
        # )
        response = requests.post(
            API_URL_TEST,
            headers=HEADERS1,
            data=xml_payload,
            timeout=60,
            verify=False,
            auth=HTTPBasicAuth(USERNAME, PASSWORD)
        )
        response.raise_for_status()

        dict_data = xmltodict.parse(response.text)
        json_data = json.loads(json.dumps(dict_data))

        # ---------------------------------------------
        # FIX: Defensive parsing
        # ---------------------------------------------
        universal_response = json_data.get("UniversalResponse")
        if not universal_response:
            print(f"❌ No UniversalResponse returned for {shipment_id}")
            print("Response:", json.dumps(json_data, indent=2))
            return

        data_section = universal_response.get("Data")
        if not data_section:
            print(f"❌ No Data section returned for {shipment_id}")
            print("Response:", json.dumps(json_data, indent=2))
            return

        uni_shipment = data_section.get("UniversalShipment")
        if not uni_shipment:
            print(f"❌ No UniversalShipment returned for {shipment_id}")
            print("Response:", json.dumps(json_data, indent=2))
            return

        shipment = safe_dict(uni_shipment.get("Shipment"))
        if not shipment:
            print(f"❌ No Shipment block found for {shipment_id}")
            print("Response:", json.dumps(json_data, indent=2))
            return

        # Continue as normal...
        documents_json = fetch_documents_for_shipment(shipment_id)
        container_records = parse_shipment_obj(shipment_id, shipment, documents_json)
        insert_container_records(container_records)

        print(f"✅ Shipment updated successfully: {shipment_id}")

    except Exception as e:
        print(f"❌ Error updating shipment {shipment_id}: {e}")
        traceback.print_exc()


# ---------------------------
# Date helpers
# ---------------------------
def parse_iso_dt(dt_str: Optional[str]) -> Optional[datetime]:
    """
    Robust ISO datetime parser.
    Fixes:
    ✔ Handles timezone-less strings by assuming UTC (+00:00)
    ✔ Handles strings with milliseconds or without
    ✔ Never returns None due to simple formatting issues
    """
    if not dt_str:
        return None

    dt_str = str(dt_str).strip()

    # If no timezone exists, assume UTC
    if "Z" not in dt_str and "+" not in dt_str and "-" not in dt_str[10:]:
        dt_str = dt_str + "+00:00"

    # Convert trailing Z to +00:00
    if dt_str.endswith("Z"):
        dt_str = dt_str.replace("Z", "+00:00")

    # Try normal ISO format directly
    try:
        return datetime.fromisoformat(dt_str)
    except Exception:
        pass

    # Fallback formats
    fmts = [
        "%Y-%m-%dT%H:%M:%S.%f%z",
        "%Y-%m-%dT%H:%M:%S%z",
        "%Y-%m-%d %H:%M:%S%z",
        "%Y-%m-%dT%H:%M:%S.%f",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
    ]

    for fmt in fmts:
        try:
            dt = datetime.strptime(dt_str, fmt)

            # If tzinfo missing, attach UTC
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)

            return dt
        except Exception:
            continue

    return None


def iso_str(dt: Optional[datetime]) -> Optional[str]:
    if not dt:
        return None
    try:
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return dt.isoformat()
    except Exception:
        return None

def calculate_delay_days(planned: Optional[str], actual: Optional[str]) -> Optional[int]:
    """
    Safe delay calculation.
    Always uses parsed normalized dates.
    Returns delay in full days (rounded).
    """
    if not planned or not actual:
        return None

    planned_dt = parse_iso_dt(planned)
    actual_dt = parse_iso_dt(actual)

    if not planned_dt or not actual_dt:
        return None

    delta = actual_dt - planned_dt
    return delta.days


# ---------------------------
# Service-level & mode helpers
# ---------------------------

def get_last_completed_event_in_sequence(
    milestones,
    transport_mode,
    service_level,
    sequence_map
):
    key = (transport_mode, service_level)
    sequence = sequence_map.get(key, [])

    if not sequence:
        return None, None, None

    milestone_lookup = {
        m.get("customField"): m
        for m in milestones
    }

    last_completed = None

    for cf_key, _ in sequence:
        m = milestone_lookup.get(cf_key)
        if m and m.get("status") == "Completed":
            last_completed = m

    if not last_completed:
        return None, None, None

    return (
        last_completed.get("delay"),
        last_completed.get("actualDate"),
        last_completed.get("eventStatus")
    )

def extract_service_level_code(shipment: Dict, subshipment: Dict) -> Optional[str]:

    # Primary location in final XML
    sub_col = shipment.get("SubShipmentCollection", {})
    sub = sub_col.get("SubShipment")

    # Handle list case
    if isinstance(sub, list):
        sub = sub[0] if sub else {}

    if isinstance(sub, dict):
        sl = sub.get("ServiceLevel")
        if isinstance(sl, dict):
            code = safe_text(sl.get("Code"))
            if code:
                return code.strip().upper()
# setting service level statically for testing
    return "DTD" 


def extract_milestones_for_mode(transport_mode: str) -> Dict[str, str]:
    """
    Return milestone mapping based on transport mode.
    Keys = custom field names in CustomizedField (XML), values = eventStatus (user-facing).
    """
    if (transport_mode or "").upper() == "SEA":
        return {
            "Opened": "Opened",
            "Carrier Booking": "Booked",
            "ETD Custom": "ETD",
            "ETA Custom": "ETA",
            "Loaded": "Loaded and delivered to port",
            "ATD Custom": "Sailed",
            "ATA Custom": "Arrived",
            "Gate Out": "Discharged",
            "Gate In Rail": "Loaded on Rail",
            "ATA Rail": "Arrived at Rail",
            "Delivered": "Delivered",
        }

    if (transport_mode or "").upper() == "AIR":
        return {
            "Opened": "Opened",
            "Carrier Booking": "Booked",
            "ETD Custom": "ETD",
            "ETA Custom": "ETA",
            "Picked": "Picked up",
            "Gate In": "Delivered To Airline (Gate In)",
            "ATD Custom": "Departed",
            "ATA Transit": "Arrival at transit point",
            "ATD Transit": "Departure from transit point",
            "ATA Custom": "Arrival at final destination",
            "Delivered": "Delivered",
        }

    return {}

# ---------------------------
# Extract milestones from CustomizedFieldCollection
# ---------------------------
def extract_milestones_from_customized_fields(customized_fields: List[Dict], transport_mode: str) -> List[Dict]:
    """
    Extract milestones for the given transport mode.
    Guarantees each milestone object contains:
      - eventStatus
      - customField
      - actualDate (or None)
      - plannedDate (None by default; builders will fill plannedDate where applicable)
      - status ("Completed" if actualDate exists else "Pending")
      - delay (None by default; builders will compute delay when possible)
    """
    milestone_map = extract_milestones_for_mode(transport_mode)
    allowed_fields = list(milestone_map.keys())

    # allow 'Discharged' as an extra custom field possibly present in some systems
    if "Discharged" not in allowed_fields:
        allowed_fields.append("Discharged")

    milestone_dict: Dict[str, Dict] = {}

    for field in safe_list(customized_fields):
        if not isinstance(field, dict):
            continue
        key = safe_text(field.get("Key")) or ""
        value = safe_text(field.get("Value")) or None

        if key not in allowed_fields:
            continue

        milestone_dict[key] = {
            "eventStatus": milestone_map.get(key, key),
            "customField": key,
            "actualDate": value,
            "plannedDate": None,
            "status": "Completed" if value else "Pending",
            "delay": None,
        }

    # Ensure canonical order: all keys from milestone_map first, then extra keys (like 'Discharged')
    milestones_list: List[Dict] = []
    for cf in milestone_map.keys():
        if cf in milestone_dict:
            milestones_list.append(milestone_dict[cf])
        else:
            milestones_list.append({
                "eventStatus": milestone_map[cf],
                "customField": cf,
                "actualDate": None,
                "plannedDate": None,
                "status": "Pending",
                "delay": None,
            })

    # Append Discharged if present as an extra CF (keeps as an extra item)
    if "Discharged" in milestone_dict:
        milestones_list.append(milestone_dict["Discharged"])

    return milestones_list

# ---------------------------
# Small helper used by builders (planned-from-ETA/ETD)
# ---------------------------
def _planned_from_eta(currentETA: Optional[str], buffer_days: int) -> Optional[str]:
    """Return ISO planned datetime string from ETA + buffer or None."""
    if not currentETA:
        return None
    dt = parse_iso_dt(currentETA)
    if not dt:
        return None
    try:
        return iso_str(dt + timedelta(days=buffer_days))
    except Exception:
        return None

def _get_cf_date(milestones_list: List[Dict], cf_name: str) -> Optional[str]:
    """Helper: get actualDate by customField name (case-insensitive)."""
    for m in safe_list(milestones_list):
        if (m.get("customField") or "").strip().lower() == cf_name.strip().lower():
            return m.get("actualDate")
    return None

# ---------------------------
# SEA builders: DTD, DTP, PTD, PTP
# ---------------------------
def build_sea_dtd_milestones(milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    SEA DTD milestone builder.
    plannedDate for Sailed = currentETD
    plannedDate for Arrived = currentETA
    Delivered planned = ETA + buffer (already implemented)
    Discharged planned = Arrived.actualDate (per user choice)
    All items include plannedDate & delay keys.
    """
    currentETA = dates.get("currentETA")
    updatedETA = dates.get("updatedETA")
    currentETD = dates.get("currentETD")
    updatedETD = dates.get("updatedETD")
    currentActualArrival = dates.get("currentActualArrival")
    updatedActualArrival = dates.get("updatedActualArrival")
    currentActualDeparture = dates.get("currentActualDeparture")
    updatedActualDeparture = dates.get("updatedActualDeparture")

    delivered_planned = None
    if currentETA:
        delivered_planned = _planned_from_eta(currentETA, delivery_buffer_days)

    def get_date_from_milestones_list(cf_name):
        for m in milestones_list or []:
            if (m.get("customField") or "").strip().lower() == cf_name.strip().lower():
                return m.get("actualDate")
        return None

    ata_custom = get_date_from_milestones_list("ATA Custom")
    atd_custom = get_date_from_milestones_list("ATD Custom")
    eta_custom = get_date_from_milestones_list("ETA Custom")
    etd_custom = get_date_from_milestones_list("ETD Custom")
    discharged_cf = get_date_from_milestones_list("Discharged")

    opened_date = get_date_from_milestones_list("Opened")
    carrier_booking_date = get_date_from_milestones_list("Carrier Booking")
    loaded_date = get_date_from_milestones_list("Loaded")
    delivered_date_cf = get_date_from_milestones_list("Delivered")

    # Priority 2 → Milestone: Gate Out (fallback) from milestone_collection
    discharged_date = discharged_cf

    if not discharged_date:
        for ms in milestone_collection or []:
            desc = (safe_text(ms.get("Description")) or safe_text(ms.get("Type")) or "").lower()
            if "gate out" in desc or desc == "discharged":
                discharged_date = get_value(ms, ["ActualDate"]) or get_value(ms, ["EstimatedDate"])
                break

    gate_out_date = None
    for ms in milestone_collection or []:
        desc = (safe_text(ms.get("Description")) or safe_text(ms.get("Type")) or "").lower()
        if "gate out" in desc:
            gate_out_date = get_value(ms, ["ActualDate"]) or get_value(ms, ["EstimatedDate"]) or None
            break

    is_rail_move_flag = False
    for ms in milestone_collection or []:
        desc = (safe_text(ms.get("Description")) or safe_text(ms.get("Type")) or "").lower()
        if "rail" in desc or "gate in rail" in desc or "loaded on rail" in desc or "arrival at rail" in desc:
            is_rail_move_flag = True
            break

    # Determine plannedDates for sailed & arrived using currentETD/currentETA (industry standard)
    sailed_planned = currentETD
    arrived_planned = currentETA

    # sailed delay calculation (uses snapshot updatedETD as snapshot planned basis)
    # sailed_delay = None
    # if atd_custom and sailed_planned:
    #     sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    sailed_delay = None
    if atd_custom and sailed_planned:
    # CASE 2: Sailed happened → use actual vs planned
        sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    # else:
        # CASE 1: Sailed NOT happened → use ETD snapshot delay
        # sailed_delay = calculate_delay_days(updatedETD, currentETD)

    arrived_date = ata_custom or currentActualArrival
    arrived_delay = None
    if arrived_date and arrived_planned:
        arrived_delay = calculate_delay_days(arrived_planned, arrived_date)

    # Determine discharged plannedDate per user rule: Arrived.actualDate (if present)
    discharged_planned = None
    if arrived_date:
        discharged_planned = arrived_date

    discharged_delay = None
    if discharged_date and discharged_planned:
        discharged_delay = calculate_delay_days(discharged_planned, discharged_date)

 
    delivered_delay = None
    if delivered_date_cf and delivered_planned:
        delivered_delay = calculate_delay_days(delivered_planned, delivered_date_cf)

    milestones_new = []


    milestones_new.append({
        "status": "Completed" if opened_date else "Pending",
        "actualDate": opened_date,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if carrier_booking_date else "Pending",
        "actualDate": carrier_booking_date,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if loaded_date else "Pending",
        "actualDate": loaded_date,
        "customField": "Loaded",
        "eventStatus": "Loaded and delivered to port",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "delay": sailed_delay,
        "status": "Completed" if atd_custom else "Pending",
        "actualDate": atd_custom,
        "customField": "ATD Custom",
        "eventStatus": "Sailed",
        "plannedDate": sailed_planned
    })


    milestones_new.append({
        "delay": arrived_delay,
        "status": "Completed" if arrived_date else "Pending",
        "actualDate": arrived_date,
        "customField": "ATA Custom",
        "eventStatus": "Arrived",
        "plannedDate": arrived_planned
    })

 
    milestones_new.append({
        "delay": discharged_delay,
        "status": "Completed" if discharged_date else "Pending",
        "actualDate": discharged_date,
        "customField": "Gate Out",
        "eventStatus": "Discharged",
        "plannedDate": discharged_planned
    })

    rail_loaded_date = _get_cf_date(milestones_list, "Gate In Rail")
    rail_arrived_date = _get_cf_date(milestones_list, "ATA Rail")

    if (not rail_loaded_date or not rail_arrived_date) and milestone_collection:
        for ms in milestone_collection:
            desc = (safe_text(ms.get("Description")) or safe_text(ms.get("Type")) or "").lower()
            if ("gate in rail" in desc or ("loaded" in desc and "rail" in desc)) and not rail_loaded_date:
                rail_loaded_date = rail_loaded_date or (get_value(ms, ["ActualDate"]) or get_value(ms, ["EstimatedDate"]))
            if (("arrived" in desc and "rail" in desc) or ("arrival at rail" in desc)) and not rail_arrived_date:
                rail_arrived_date = rail_arrived_date or (get_value(ms, ["ActualDate"]) or get_value(ms, ["EstimatedDate"]))

    if is_rail_move_flag or rail_loaded_date or rail_arrived_date:
        milestones_new.append({
            "status": "Completed" if rail_loaded_date else "Pending",
            "actualDate": rail_loaded_date,
            "customField": "Gate In Rail",
            "eventStatus": "Loaded on Rail",
            "plannedDate": None,
            "delay": None
        })
        milestones_new.append({
            "status": "Completed" if rail_arrived_date else "Pending",
            "actualDate": rail_arrived_date,
            "customField": "ATA Rail",
            "eventStatus": "Arrived at Rail",
            "plannedDate": None,
            "delay": None
        })
    else:
        milestones_new.append({
            "status": "Pending",
            "actualDate": None,
            "customField": "Gate In Rail",
            "eventStatus": "Loaded on Rail",
            "plannedDate": None,
            "delay": None
        })
        milestones_new.append({
            "status": "Pending",
            "actualDate": None,
            "customField": "ATA Rail",
            "eventStatus": "Arrived at Rail",
            "plannedDate": None,
            "delay": None
        })

    # 9 Delivered (planned = ETA + buffer)
    milestones_new.append({
        "delay": delivered_delay,
        "status": "Completed" if delivered_date_cf else "Pending",
        "actualDate": delivered_date_cf,
        "customField": "Delivered",
        "eventStatus": "Delivered",
        "plannedDate": delivered_planned
    })

    return milestones_new

# def build_sea_dtp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
#     """
#     SEA DTP (Door -> Port)
#     Sequence:
#     1. Opened
#     2. Booked
#     3. Loaded and delivered to port
#     4. Sailed
#     5. Arrived
#     6. Discharged
#     7. Gate In Rail
#     8. Arrived at Rail
#     Discharged plannedDate = Arrived.actualDate when available
#     """
#     if (service_level or "").upper() != "DTP":
#         return []

#     currentETA = dates.get("currentETA")
#     updatedETA = dates.get("updatedETA")
#     currentETD = dates.get("currentETD")
#     updatedETD = dates.get("updatedETD")

#     opened = _get_cf_date(milestones_list, "Opened")
#     booked = _get_cf_date(milestones_list, "Carrier Booking")
#     loaded = _get_cf_date(milestones_list, "Loaded")
#     atd_custom = _get_cf_date(milestones_list, "ATD Custom")
#     ata_custom = _get_cf_date(milestones_list, "ATA Custom")
#     discharged_cf = _get_cf_date(milestones_list, "Discharged")
#     gate_in_rail = _get_cf_date(milestones_list, "Gate In Rail")
#     ata_rail = _get_cf_date(milestones_list, "ATA Rail")
#     delivered_cf = _get_cf_date(milestones_list, "Delivered")

#     sailed_planned = currentETD
#     arrived_planned = currentETA

#     # sailed_delay = None
#     # if atd_custom and sailed_planned:
#     #     sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    

#     arrived_date = ata_custom or dates.get("currentActualArrival")
#     arrived_delay = None
#     if arrived_date and arrived_planned:
#         arrived_delay = calculate_delay_days(arrived_planned, arrived_date)

#     discharged_planned = arrived_date if arrived_date else None
#     discharged_delay = None
#     if discharged_cf and discharged_planned:
#         discharged_delay = calculate_delay_days(discharged_planned, discharged_cf)

#     milestones_new = []

#     # 1 Opened
#     milestones_new.append({
#         "status": "Completed" if opened else "Pending",
#         "actualDate": opened,
#         "customField": "Opened",
#         "eventStatus": "Opened",
#         "plannedDate": None,
#         "delay": None
#     })

#     # 2 Booked
#     milestones_new.append({
#         "status": "Completed" if booked else "Pending",
#         "actualDate": booked,
#         "customField": "Carrier Booking",
#         "eventStatus": "Booked",
#         "plannedDate": None,
#         "delay": None
#     })

#     # 3 Loaded and delivered to port
#     milestones_new.append({
#         "status": "Completed" if loaded else "Pending",
#         "actualDate": loaded,
#         "customField": "Loaded",
#         "eventStatus": "Loaded and delivered to port",
#         "plannedDate": None,
#         "delay": None
#     })

#     # 4 Sailed
#     milestones_new.append({
#         "delay": sailed_delay,
#         "status": "Completed" if atd_custom else "Pending",
#         "actualDate": atd_custom,
#         "customField": "ATD Custom",
#         "eventStatus": "Sailed",
#         "plannedDate": sailed_planned
#     })

#     # 5 Arrived
#     milestones_new.append({
#         "delay": arrived_delay,
#         "status": "Completed" if arrived_date else "Pending",
#         "actualDate": arrived_date,
#         "customField": "ATA Custom",
#         "eventStatus": "Arrived",
#         "plannedDate": arrived_planned
#     })

#     # 6 Discharged
#     milestones_new.append({
#         "delay": discharged_delay,
#         "status": "Completed" if discharged_cf else "Pending",
#         "actualDate": discharged_cf,
#         "customField": "Gate Out",
#         "eventStatus": "Discharged",
#         "plannedDate": discharged_planned
#     })

#     # 7 & 8 Rail
#     if gate_in_rail or ata_rail:
#         milestones_new.append({
#             "status": "Completed" if gate_in_rail else "Pending",
#             "actualDate": gate_in_rail,
#             "customField": "Gate In Rail",
#             "eventStatus": "Loaded on Rail",
#             "plannedDate": None,
#             "delay": None
#         })
#         milestones_new.append({
#             "status": "Completed" if ata_rail else "Pending",
#             "actualDate": ata_rail,
#             "customField": "ATA Rail",
#             "eventStatus": "Arrived at Rail",
#             "plannedDate": None,
#             "delay": None
#         })
#     else:
#         milestones_new.append({
#             "status": "Pending",
#             "actualDate": None,
#             "customField": "Gate In Rail",
#             "eventStatus": "Loaded on Rail",
#             "plannedDate": None,
#             "delay": None
#         })
#         milestones_new.append({
#             "status": "Pending",
#             "actualDate": None,
#             "customField": "ATA Rail",
#             "eventStatus": "Arrived at Rail",
#             "plannedDate": None,
#             "delay": None
#         })

#     # Note: DTP does not include 'Delivered' planned by default (it's Door->Port)
#     return milestones_new
def build_sea_dtp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    SEA DTP (Door -> Port)
    Sequence:
    1. Opened
    2. Booked
    3. Loaded and delivered to port
    4. Sailed
    5. Arrived
    6. Discharged
    7. Gate In Rail
    8. Arrived at Rail
    Discharged plannedDate = Arrived.actualDate when available
    """
    if (service_level or "").upper() != "DTP":
        return []

    currentETA = dates.get("currentETA")
    updatedETA = dates.get("updatedETA")
    currentETD = dates.get("currentETD")
    updatedETD = dates.get("updatedETD")

    opened = _get_cf_date(milestones_list, "Opened")
    booked = _get_cf_date(milestones_list, "Carrier Booking")
    loaded = _get_cf_date(milestones_list, "Loaded")
    atd_custom = _get_cf_date(milestones_list, "ATD Custom")
    ata_custom = _get_cf_date(milestones_list, "ATA Custom")
    discharged_cf = _get_cf_date(milestones_list, "Discharged")
    gate_in_rail = _get_cf_date(milestones_list, "Gate In Rail")
    ata_rail = _get_cf_date(milestones_list, "ATA Rail")

    # ---------------------------
    # 🔥 FIX: Add sailed_delay logic back
    # ---------------------------
    sailed_planned = currentETD

    # if atd_custom:  
    #     # sailed already happened
    #     sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    sailed_delay = None
    if atd_custom and sailed_planned:
    # CASE 2: Sailed happened → use actual vs planned
        sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    # else:
    #     # sailed NOT yet happened — use ETD snapshot
    #     sailed_delay = calculate_delay_days(updatedETD, currentETD)

    # Arrived
    arrived_date = ata_custom or dates.get("currentActualArrival")
    arrived_planned = currentETA
    arrived_delay = None
    if arrived_date and arrived_planned:
        arrived_delay = calculate_delay_days(arrived_planned, arrived_date)

    # Discharged
    discharged_planned = arrived_date if arrived_date else None
    discharged_delay = None
    if discharged_cf and discharged_planned:
        discharged_delay = calculate_delay_days(discharged_planned, discharged_cf)

    milestones_new = []

    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if loaded else "Pending",
        "actualDate": loaded,
        "customField": "Loaded",
        "eventStatus": "Loaded and delivered to port",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "delay": sailed_delay,
        "status": "Completed" if atd_custom else "Pending",
        "actualDate": atd_custom,
        "customField": "ATD Custom",
        "eventStatus": "Sailed",
        "plannedDate": sailed_planned
    })

    milestones_new.append({
        "delay": arrived_delay,
        "status": "Completed" if arrived_date else "Pending",
        "actualDate": arrived_date,
        "customField": "ATA Custom",
        "eventStatus": "Arrived",
        "plannedDate": arrived_planned
    })

    milestones_new.append({
        "delay": discharged_delay,
        "status": "Completed" if discharged_cf else "Pending",
        "actualDate": discharged_cf,
        "customField": "Gate Out",
        "eventStatus": "Discharged",
        "plannedDate": discharged_planned
    })

    # RAIL
    if gate_in_rail or ata_rail:
        milestones_new.append({
            "status": "Completed" if gate_in_rail else "Pending",
            "actualDate": gate_in_rail,
            "customField": "Gate In Rail",
            "eventStatus": "Loaded on Rail",
            "plannedDate": None,
            "delay": None
        })
        milestones_new.append({
            "status": "Completed" if ata_rail else "Pending",
            "actualDate": ata_rail,
            "customField": "ATA Rail",
            "eventStatus": "Arrived at Rail",
            "plannedDate": None,
            "delay": None
        })
    else:
        milestones_new.append({
            "status": "Pending",
            "actualDate": None,
            "customField": "Gate In Rail",
            "eventStatus": "Loaded on Rail",
            "plannedDate": None,
            "delay": None
        })
        milestones_new.append({
            "status": "Pending",
            "actualDate": None,
            "customField": "ATA Rail",
            "eventStatus": "Arrived at Rail",
            "plannedDate": None,
            "delay": None
        })

    return milestones_new


def build_sea_ptd_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    SEA PTD (Port -> Door)
    1. Opened
    2. Booked
    3. Loaded
    4. Sailed
    5. Arrived
    6. Discharged
    7. Gate In Rail
    8. Arrived Rail
    9. Delivered (planned = ETA + buffer)
    Discharged plannedDate = Arrived.actualDate when available
    """
    if (service_level or "").upper() != "PTD":
        return []

    currentETA = dates.get("currentETA")
    updatedETA = dates.get("updatedETA")
    currentETD = dates.get("currentETD")
    updatedETD = dates.get("updatedETD")

    opened = _get_cf_date(milestones_list, "Opened")
    booked = _get_cf_date(milestones_list, "Carrier Booking")
    loaded = _get_cf_date(milestones_list, "Loaded")
    atd_custom = _get_cf_date(milestones_list, "ATD Custom")
    ata_custom = _get_cf_date(milestones_list, "ATA Custom")
    discharged_cf = _get_cf_date(milestones_list, "Discharged")
    gate_in_rail = _get_cf_date(milestones_list, "Gate In Rail")
    ata_rail = _get_cf_date(milestones_list, "ATA Rail")
    delivered_cf = _get_cf_date(milestones_list, "Delivered")

    delivered_planned = _planned_from_eta(currentETA, delivery_buffer_days)

    sailed_planned = currentETD
    # sailed_delay = None
    # if atd_custom and sailed_planned:
    #     sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    # if atd_custom:  
    # # CASE 2: Sailed happened → use actual vs planned
    #     sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    sailed_delay = None
    if atd_custom and sailed_planned:
    # CASE 2: Sailed happened → use actual vs planned
        sailed_delay = calculate_delay_days(sailed_planned, atd_custom)
    # else:
    #     # CASE 1: Sailed NOT happened → use ETD snapshot delay
    #     sailed_delay = calculate_delay_days(updatedETD, currentETD)

    arrived_date = ata_custom or dates.get("currentActualArrival")
    arrived_planned = currentETA
    arrived_delay = None
    if arrived_date and arrived_planned:
        arrived_delay = calculate_delay_days(arrived_planned, arrived_date)

    discharged_planned = arrived_date if arrived_date else None
    discharged_delay = None
    if discharged_cf and discharged_planned:
        discharged_delay = calculate_delay_days(discharged_planned, discharged_cf)

    delivered_delay = None
    if delivered_cf and delivered_planned:
        delivered_delay = calculate_delay_days(delivered_planned, delivered_cf)

    milestones_new = []

    # 1 Opened
    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    # 2 Booked
    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    # 3 Loaded
    milestones_new.append({
        "status": "Completed" if loaded else "Pending",
        "actualDate": loaded,
        "customField": "Loaded",
        "eventStatus": "Loaded and delivered to port",
        "plannedDate": None,
        "delay": None
    })

    # 4 Sailed
    milestones_new.append({
        "delay": sailed_delay,
        "status": "Completed" if atd_custom else "Pending",
        "actualDate": atd_custom,
        "customField": "ATD Custom",
        "eventStatus": "Sailed",
        "plannedDate": sailed_planned
    })

    # 5 Arrived
    milestones_new.append({
        "delay": arrived_delay,
        "status": "Completed" if arrived_date else "Pending",
        "actualDate": arrived_date,
        "customField": "ATA Custom",
        "eventStatus": "Arrived",
        "plannedDate": arrived_planned
    })

    # 6 Discharged
    milestones_new.append({
        "delay": discharged_delay,
        "status": "Completed" if discharged_cf else "Pending",
        "actualDate": discharged_cf,
        "customField": "Gate Out",
        "eventStatus": "Discharged",
        "plannedDate": discharged_planned
    })

    # 7 & 8 Rail placeholders
    if gate_in_rail or ata_rail:
        milestones_new.append({
            "status": "Completed" if gate_in_rail else "Pending",
            "actualDate": gate_in_rail,
            "customField": "Gate In Rail",
            "eventStatus": "Loaded on Rail",
            "plannedDate": None,
            "delay": None
        })
        milestones_new.append({
            "status": "Completed" if ata_rail else "Pending",
            "actualDate": ata_rail,
            "customField": "ATA Rail",
            "eventStatus": "Arrived at Rail",
            "plannedDate": None,
            "delay": None
        })
    else:
        milestones_new.append({
            "status": "Pending",
            "actualDate": None,
            "customField": "Gate In Rail",
            "eventStatus": "Loaded on Rail",
            "plannedDate": None,
            "delay": None
        })
        milestones_new.append({
            "status": "Pending",
            "actualDate": None,
            "customField": "ATA Rail",
            "eventStatus": "Arrived at Rail",
            "plannedDate": None,
            "delay": None
        })

    # 9 Delivered
    milestones_new.append({
        "delay": delivered_delay,
        "status": "Completed" if delivered_cf else "Pending",
        "actualDate": delivered_cf,
        "customField": "Delivered",
        "eventStatus": "Delivered",
        "plannedDate": delivered_planned
    })

    return milestones_new

# def build_sea_ptp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
#     """
#     SEA PTP (Port -> Port)
#     Reuse PTD but Delivered may be missing depending on CFs. Discharged plannedDate = Arrived.actualDate when available.
#     """
#     if (service_level or "").upper() != "PTP":
#         return []

#     # reuse PTD builder logic but keep Delivered handling flexible
#     return build_sea_ptd_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)




def build_sea_ptp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    SEA PTP (Port -> Port)
    Final Required Sequence:
    1. Opened
    2. Booked
    3. Loaded and delivered to port
    4. Sailed (planned = currentETD)
    5. Arrived (planned = currentETA)
    6. Discharged (planned = Arrived.actualDate)
    7. Loaded on Rail (optional)
    8. Arrived at Rail (optional)
    9. Delivered (planned = ETA + buffer)
    """

    if (service_level or "").upper() != "PTP":
        return []

    currentETA = dates.get("currentETA")
    currentETD = dates.get("currentETD")
    delivered_planned = _planned_from_eta(currentETA, delivery_buffer_days)

    # Extract actuals
    opened = _get_cf_date(milestones_list, "Opened")
    booked = _get_cf_date(milestones_list, "Carrier Booking")
    loaded = _get_cf_date(milestones_list, "Loaded")

    sailed_actual = _get_cf_date(milestones_list, "ATD Custom")
    arrived_actual = _get_cf_date(milestones_list, "ATA Custom")
    discharged_actual = _get_cf_date(milestones_list, "Discharged") or _get_cf_date(milestones_list, "Gate Out")

    rail_in_actual = _get_cf_date(milestones_list, "Gate In Rail")
    rail_arrived_actual = _get_cf_date(milestones_list, "ATA Rail")

    delivered_actual = _get_cf_date(milestones_list, "Delivered")

    # Planned dates
    sailed_planned = currentETD
    arrived_planned = currentETA
    discharged_planned = arrived_actual  # industry standard

    # Delays
    sailed_delay = calculate_delay_days(sailed_planned, sailed_actual) if sailed_actual else None
    arrived_delay = calculate_delay_days(arrived_planned, arrived_actual) if arrived_planned and arrived_actual else None
    discharged_delay = calculate_delay_days(discharged_planned, discharged_actual) if discharged_planned and discharged_actual else None
    delivered_delay = calculate_delay_days(delivered_planned, delivered_actual) if delivered_planned and delivered_actual else None

    milestones_new = []

    # 1 Opened
    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    # 2 Booked
    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    # 3 Loaded
    milestones_new.append({
        "status": "Completed" if loaded else "Pending",
        "actualDate": loaded,
        "customField": "Loaded",
        "eventStatus": "Loaded and delivered to port",
        "plannedDate": None,
        "delay": None
    })

    # 4 Sailed
    milestones_new.append({
        "delay": sailed_delay,
        "status": "Completed" if sailed_actual else "Pending",
        "actualDate": sailed_actual,
        "customField": "ATD Custom",
        "eventStatus": "Sailed",
        "plannedDate": sailed_planned
    })

    # 5 Arrived
    milestones_new.append({
        "delay": arrived_delay,
        "status": "Completed" if arrived_actual else "Pending",
        "actualDate": arrived_actual,
        "customField": "ATA Custom",
        "eventStatus": "Arrived",
        "plannedDate": arrived_planned
    })

    # 6 Discharged
    milestones_new.append({
        "delay": discharged_delay,
        "status": "Completed" if discharged_actual else "Pending",
        "actualDate": discharged_actual,
        "customField": "Gate Out",
        "eventStatus": "Discharged",
        "plannedDate": discharged_planned
    })

    # 7 Rail Loaded
    milestones_new.append({
        "status": "Completed" if rail_in_actual else "Pending",
        "actualDate": rail_in_actual,
        "customField": "Gate In Rail",
        "eventStatus": "Loaded on Rail",
        "plannedDate": None,
        "delay": None
    })

    # 8 Rail Arrived
    milestones_new.append({
        "status": "Completed" if rail_arrived_actual else "Pending",
        "actualDate": rail_arrived_actual,
        "customField": "ATA Rail",
        "eventStatus": "Arrived at Rail",
        "plannedDate": None,
        "delay": None
    })

    # 9 Delivered
    milestones_new.append({
        "delay": delivered_delay,
        "status": "Completed" if delivered_actual else "Pending",
        "actualDate": delivered_actual,
        "customField": "Delivered",
        "eventStatus": "Delivered",
        "plannedDate": delivered_planned
    })

    return milestones_new



# ---------------------------
# AIR builders: DTD, DTP, PTD, PTP
# ---------------------------
def build_air_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    AIR DTD (Door -> Door) preserved behavior.
    Sequence preserved and plannedDates applied to Departed/Arrival/Delivered where applicable:
      - Departed plannedDate = currentETD
      - Arrival plannedDate = currentETA
      - Delivered planned = ETA + buffer (if delivered CF exists)
    Delivered delay computed when both planned & actual exist.
    """
    if (service_level or "").upper() != "DTD":
        return []

    currentETA = dates.get("currentETA")
    updatedETA = dates.get("updatedETA")
    currentETD = dates.get("currentETD")
    updatedETD = dates.get("updatedETD")

    def get(cf_name):
        for m in milestones_list or []:
            if (m.get("customField") or "").strip().lower() == cf_name.strip().lower():
                return m.get("actualDate")
        return None

    opened = get("Opened")
    booked = get("Carrier Booking")
    picked = get("Picked")
    gate_in = get("Gate In")
    atd_custom = get("ATD Custom")
    ata_transit = get("ATA Transit")
    atd_transit = get("ATD Transit")
    ata_final = get("ATA Custom")
    delivered_cf = get("Delivered")

    delivered_planned = _planned_from_eta(currentETA, delivery_buffer_days)

    depart_planned = currentETD
    arrival_planned = currentETA

    depart_delay = None
    if atd_custom and depart_planned:
        depart_delay = calculate_delay_days(depart_planned, atd_custom)

    arrival_delay = None
    if ata_final and arrival_planned:
        arrival_delay = calculate_delay_days(arrival_planned, ata_final)

    delivered_delay = None
    if delivered_cf and delivered_planned:
        delivered_delay = calculate_delay_days(delivered_planned, delivered_cf)

    milestones_new = []

    # 1 Opened
    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    # 2 Booked
    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    # 3 Picked up
    milestones_new.append({
        "status": "Completed" if picked else "Pending",
        "actualDate": picked,
        "customField": "Picked",
        "eventStatus": "Picked up",
        "plannedDate": None,
        "delay": None
    })

    # 4 Delivered to airline (Gate In)
    milestones_new.append({
        "status": "Completed" if gate_in else "Pending",
        "actualDate": gate_in,
        "customField": "Gate In",
        "eventStatus": "Delivered to airline",
        "plannedDate": None,
        "delay": None
    })

    # 5 Departed
    milestones_new.append({
        "delay": depart_delay,
        "status": "Completed" if atd_custom else "Pending",
        "actualDate": atd_custom,
        "customField": "ATD Custom",
        "eventStatus": "Departed",
        "plannedDate": depart_planned
    })

    # 6 Arrival at transit point (optional)
    milestones_new.append({
        "status": "Completed" if ata_transit else "Pending",
        "actualDate": ata_transit,
        "customField": "ATA Transit",
        "eventStatus": "Arrival at transit point",
        "plannedDate": None,
        "delay": None
    })

    # 7 Departure from transit point (optional)
    milestones_new.append({
        "status": "Completed" if atd_transit else "Pending",
        "actualDate": atd_transit,
        "customField": "ATD Transit",
        "eventStatus": "Departure from transit point",
        "plannedDate": None,
        "delay": None
    })

    # 8 Arrival at final destination
    milestones_new.append({
        "delay": arrival_delay,
        "status": "Completed" if ata_final else "Pending",
        "actualDate": ata_final,
        "customField": "ATA Custom",
        "eventStatus": "Arrival at final destination",
        "plannedDate": arrival_planned
    })

    # 9 Delivered (planned = ETA + buffer)
    milestones_new.append({
        "delay": delivered_delay,
        "status": "Completed" if delivered_cf else "Pending",
        "actualDate": delivered_cf,
        "customField": "Delivered",
        "eventStatus": "Delivered",
        "plannedDate": delivered_planned
    })

    return milestones_new

# def build_air_dtp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
#     """
#     AIR DTP (Door -> Port)
#     Sequence:
#     1. Opened
#     2. Booked
#     3. Picked up
#     4. Delivered to airline (Gate In)
#     5. Departed
#     6. Arrival at final destination
#     (No Delivered)
#     """
#     if (service_level or "").upper() != "DTP":
#         return []

#     currentETA = dates.get("currentETA")
#     updatedETA = dates.get("updatedETA")
#     currentETD = dates.get("currentETD")
#     updatedETD = dates.get("updatedETD")

#     opened = _get_cf_date(milestones_list, "Opened")
#     booked = _get_cf_date(milestones_list, "Carrier Booking")
#     picked = _get_cf_date(milestones_list, "Picked")
#     gate_in = _get_cf_date(milestones_list, "Gate In")
#     atd_custom = _get_cf_date(milestones_list, "ATD Custom")
#     ata_final = _get_cf_date(milestones_list, "ATA Custom")

#     depart_planned = currentETD
#     arrival_planned = currentETA

#     depart_delay = None
#     if atd_custom and depart_planned:
#         depart_delay = calculate_delay_days(depart_planned, atd_custom)

#     arrival_delay = None
#     if ata_final and arrival_planned:
#         arrival_delay = calculate_delay_days(arrival_planned, ata_final)

#     milestones_new = []

#     milestones_new.append({
#         "status": "Completed" if opened else "Pending",
#         "actualDate": opened,
#         "customField": "Opened",
#         "eventStatus": "Opened",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "status": "Completed" if booked else "Pending",
#         "actualDate": booked,
#         "customField": "Carrier Booking",
#         "eventStatus": "Booked",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "status": "Completed" if picked else "Pending",
#         "actualDate": picked,
#         "customField": "Picked",
#         "eventStatus": "Picked up",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "status": "Completed" if gate_in else "Pending",
#         "actualDate": gate_in,
#         "customField": "Gate In",
#         "eventStatus": "Delivered to airline",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "delay": depart_delay,
#         "status": "Completed" if atd_custom else "Pending",
#         "actualDate": atd_custom,
#         "customField": "ATD Custom",
#         "eventStatus": "Departed",
#         "plannedDate": depart_planned
#     })

#     milestones_new.append({
#         "delay": arrival_delay,
#         "status": "Completed" if ata_final else "Pending",
#         "actualDate": ata_final,
#         "customField": "ATA Custom",
#         "eventStatus": "Arrival at final destination",
#         "plannedDate": arrival_planned
#     })

#     return milestones_new

def build_air_dtp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    AIR DTP (Door -> Port)
    Final Required Sequence:
    1. Opened
    2. Booked (with ETA/ETD)
    3. Picked up
    4. Delivered to airline (Gate In)
    5. Departed (planned = currentETD)
    6. Arrival at transit point (optional)
    7. Departure from transit point (optional)
    8. Arrival at final destination (planned = currentETA)
    """

    if (service_level or "").upper() != "DTP":
        return []

    currentETA = dates.get("currentETA")
    currentETD = dates.get("currentETD")

    # Extract actual dates
    opened = _get_cf_date(milestones_list, "Opened")
    booked = _get_cf_date(milestones_list, "Carrier Booking")
    picked = _get_cf_date(milestones_list, "Picked")
    gate_in = _get_cf_date(milestones_list, "Gate In")
    departed_actual = _get_cf_date(milestones_list, "ATD Custom")

    arrival_transit = _get_cf_date(milestones_list, "ATA Transit")
    departure_transit = _get_cf_date(milestones_list, "ATD Transit")

    arrival_final = _get_cf_date(milestones_list, "ATA Custom")

    # Planned dates
    depart_planned = currentETD
    arrival_planned = currentETA

    # Delays
    depart_delay = calculate_delay_days(depart_planned, departed_actual) if departed_actual else None
    arrival_delay = calculate_delay_days(arrival_planned, arrival_final) if (arrival_planned and arrival_final) else None

    milestones_new = []

    # 1 Opened
    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    # 2 Booked
    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    # 3 Picked up
    milestones_new.append({
        "status": "Completed" if picked else "Pending",
        "actualDate": picked,
        "customField": "Picked",
        "eventStatus": "Picked up",
        "plannedDate": None,
        "delay": None
    })

    # 4 Delivered to airline
    milestones_new.append({
        "status": "Completed" if gate_in else "Pending",
        "actualDate": gate_in,
        "customField": "Gate In",
        "eventStatus": "Delivered to airline",
        "plannedDate": None,
        "delay": None
    })

    # 5 Departed (with planned/actual/delay)
    milestones_new.append({
        "delay": depart_delay,
        "status": "Completed" if departed_actual else "Pending",
        "actualDate": departed_actual,
        "customField": "ATD Custom",
        "eventStatus": "Departed",
        "plannedDate": depart_planned
    })

    # 6 Arrival at transit (optional)
    milestones_new.append({
        "status": "Completed" if arrival_transit else "Pending",
        "actualDate": arrival_transit,
        "customField": "ATA Transit",
        "eventStatus": "Arrival at transit point",
        "plannedDate": None,
        "delay": None
    })

    # 7 Departure from transit (optional)
    milestones_new.append({
        "status": "Completed" if departure_transit else "Pending",
        "actualDate": departure_transit,
        "customField": "ATD Transit",
        "eventStatus": "Departure from transit point",
        "plannedDate": None,
        "delay": None
    })

    # 8 Arrival at final destination (with planned/actual/delay)
    milestones_new.append({
        "delay": arrival_delay,
        "status": "Completed" if arrival_final else "Pending",
        "actualDate": arrival_final,
        "customField": "ATA Custom",
        "eventStatus": "Arrival at final destination",
        "plannedDate": arrival_planned
    })

    return milestones_new


def build_air_ptd_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    AIR PTD (Port -> Door)
    1. Opened
    2. Booked
    3. Delivered to airline (Gate In)
    4. Departed
    5. Arrival at transit (opt)
    6. Departure from transit (opt)
    7. Arrival at final destination
    8. Delivered
    Delivered delay computed when possible.
    """
    if (service_level or "").upper() != "PTD":
        return []

    currentETA = dates.get("currentETA")
    updatedETA = dates.get("updatedETA")
    currentETD = dates.get("currentETD")
    updatedETD = dates.get("updatedETD")

    opened = _get_cf_date(milestones_list, "Opened")
    booked = _get_cf_date(milestones_list, "Carrier Booking")
    gate_in = _get_cf_date(milestones_list, "Gate In")
    atd_custom = _get_cf_date(milestones_list, "ATD Custom")
    ata_transit = _get_cf_date(milestones_list, "ATA Transit")
    atd_transit = _get_cf_date(milestones_list, "ATD Transit")
    ata_final = _get_cf_date(milestones_list, "ATA Custom")
    delivered_cf = _get_cf_date(milestones_list, "Delivered")

    delivered_planned = _planned_from_eta(currentETA, delivery_buffer_days)

    depart_planned = currentETD
    arrival_planned = currentETA

    depart_delay = None
    if atd_custom and depart_planned:
        depart_delay = calculate_delay_days(depart_planned, atd_custom)

    arrival_delay = None
    if ata_final and arrival_planned:
        arrival_delay = calculate_delay_days(arrival_planned, ata_final)

    delivered_delay = None
    if delivered_cf and delivered_planned:
        delivered_delay = calculate_delay_days(delivered_planned, delivered_cf)

    milestones_new = []

    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if gate_in else "Pending",
        "actualDate": gate_in,
        "customField": "Gate In",
        "eventStatus": "Delivered to airline",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "delay": depart_delay,
        "status": "Completed" if atd_custom else "Pending",
        "actualDate": atd_custom,
        "customField": "ATD Custom",
        "eventStatus": "Departed",
        "plannedDate": depart_planned
    })

    milestones_new.append({
        "status": "Completed" if ata_transit else "Pending",
        "actualDate": ata_transit,
        "customField": "ATA Transit",
        "eventStatus": "Arrival at transit point",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "status": "Completed" if atd_transit else "Pending",
        "actualDate": atd_transit,
        "customField": "ATD Transit",
        "eventStatus": "Departure from transit point",
        "plannedDate": None,
        "delay": None
    })

    milestones_new.append({
        "delay": arrival_delay,
        "status": "Completed" if ata_final else "Pending",
        "actualDate": ata_final,
        "customField": "ATA Custom",
        "eventStatus": "Arrival at final destination",
        "plannedDate": arrival_planned
    })

    milestones_new.append({
        "delay": delivered_delay,
        "status": "Completed" if delivered_cf else "Pending",
        "actualDate": delivered_cf,
        "customField": "Delivered",
        "eventStatus": "Delivered",
        "plannedDate": delivered_planned
    })

    return milestones_new

# def build_air_ptp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
#     """
#     AIR PTP (Port -> Port)
#     Sequence:
#     1. Opened
#     2. Booked
#     3. Delivered to airline (Gate In)
#     4. Departed
#     5. Arrival at final destination
#     """
#     if (service_level or "").upper() != "PTP":
#         return []

#     currentETA = dates.get("currentETA")
#     updatedETA = dates.get("updatedETA")
#     currentETD = dates.get("currentETD")
#     updatedETD = dates.get("updatedETD")

#     opened = _get_cf_date(milestones_list, "Opened")
#     booked = _get_cf_date(milestones_list, "Carrier Booking")
#     gate_in = _get_cf_date(milestones_list, "Gate In")
#     atd_custom = _get_cf_date(milestones_list, "ATD Custom")
#     ata_final = _get_cf_date(milestones_list, "ATA Custom")

#     depart_planned = currentETD
#     arrival_planned = currentETA

#     depart_delay = None
#     if atd_custom and depart_planned:
#         depart_delay = calculate_delay_days(depart_planned, atd_custom)

#     arrival_delay = None
#     if ata_final and arrival_planned:
#         arrival_delay = calculate_delay_days(arrival_planned, ata_final)

#     milestones_new = []

#     milestones_new.append({
#         "status": "Completed" if opened else "Pending",
#         "actualDate": opened,
#         "customField": "Opened",
#         "eventStatus": "Opened",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "status": "Completed" if booked else "Pending",
#         "actualDate": booked,
#         "customField": "Carrier Booking",
#         "eventStatus": "Booked",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "status": "Completed" if gate_in else "Pending",
#         "actualDate": gate_in,
#         "customField": "Gate In",
#         "eventStatus": "Delivered to airline",
#         "plannedDate": None,
#         "delay": None
#     })

#     milestones_new.append({
#         "delay": depart_delay,
#         "status": "Completed" if atd_custom else "Pending",
#         "actualDate": atd_custom,
#         "customField": "ATD Custom",
#         "eventStatus": "Departed",
#         "plannedDate": depart_planned
#     })

#     milestones_new.append({
#         "delay": arrival_delay,
#         "status": "Completed" if ata_final else "Pending",
#         "actualDate": ata_final,
#         "customField": "ATA Custom",
#         "eventStatus": "Arrival at final destination",
#         "plannedDate": arrival_planned
#     })

#     return milestones_new

def build_air_ptp_milestones(service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict, delivery_buffer_days=4) -> List[Dict]:
    """
    AIR PTP (Port -> Port)
    Final Required Sequence:
    1. Opened
    2. Booked
    3. Delivered to airline (Gate In)
    4. Departed (planned = currentETD)
    5. Arrival at transit point (optional)
    6. Departure from transit point (optional)
    7. Arrival at final destination (planned = currentETA)
    """

    if (service_level or "").upper() != "PTP":
        return []

    currentETA = dates.get("currentETA")
    currentETD = dates.get("currentETD")

    # Extract actuals
    opened = _get_cf_date(milestones_list, "Opened")
    booked = _get_cf_date(milestones_list, "Carrier Booking")
    gate_in = _get_cf_date(milestones_list, "Gate In")
    departed_actual = _get_cf_date(milestones_list, "ATD Custom")

    arrival_transit = _get_cf_date(milestones_list, "ATA Transit")
    departure_transit = _get_cf_date(milestones_list, "ATD Transit")

    arrival_final = _get_cf_date(milestones_list, "ATA Custom")

    # Planned dates
    depart_planned = currentETD
    arrival_planned = currentETA

    # Delay calculations
    depart_delay = calculate_delay_days(depart_planned, departed_actual) if departed_actual else None
    arrival_delay = calculate_delay_days(arrival_planned, arrival_final) if (arrival_planned and arrival_final) else None

    milestones_new = []

    # 1 Opened
    milestones_new.append({
        "status": "Completed" if opened else "Pending",
        "actualDate": opened,
        "customField": "Opened",
        "eventStatus": "Opened",
        "plannedDate": None,
        "delay": None
    })

    # 2 Booked
    milestones_new.append({
        "status": "Completed" if booked else "Pending",
        "actualDate": booked,
        "customField": "Carrier Booking",
        "eventStatus": "Booked",
        "plannedDate": None,
        "delay": None
    })

    # 3 Delivered to airline (Gate In)
    milestones_new.append({
        "status": "Completed" if gate_in else "Pending",
        "actualDate": gate_in,
        "customField": "Gate In",
        "eventStatus": "Delivered to airline",
        "plannedDate": None,
        "delay": None
    })

    # 4 Departed
    milestones_new.append({
        "delay": depart_delay,
        "status": "Completed" if departed_actual else "Pending",
        "actualDate": departed_actual,
        "customField": "ATD Custom",
        "eventStatus": "Departed",
        "plannedDate": depart_planned
    })

    # 5 Arrival at transit point (optional)
    milestones_new.append({
        "status": "Completed" if arrival_transit else "Pending",
        "actualDate": arrival_transit,
        "customField": "ATA Transit",
        "eventStatus": "Arrival at transit point",
        "plannedDate": None,
        "delay": None
    })

    # 6 Departure from transit point (optional)
    milestones_new.append({
        "status": "Completed" if departure_transit else "Pending",
        "actualDate": departure_transit,
        "customField": "ATD Transit",
        "eventStatus": "Departure from transit point",
        "plannedDate": None,
        "delay": None
    })

    # 7 Arrival at final destination
    milestones_new.append({
        "delay": arrival_delay,
        "status": "Completed" if arrival_final else "Pending",
        "actualDate": arrival_final,
        "customField": "ATA Custom",
        "eventStatus": "Arrival at final destination",
        "plannedDate": arrival_planned
    })

    return milestones_new

def dt(o):
    if isinstance(o, datetime):
        return o.isoformat()
    return o
# ---------------------------
# Router for building milestones_new
# ---------------------------
def build_milestones_new(transport_mode: str, service_level: str, milestones_list: List[Dict], milestone_collection: List[Dict], dates: Dict , delivery_buffer_days=4) -> List[Dict]:
    """
    Unified entry for building milestones_new for SEA and AIR.
    Allowed service levels: DTD, PTD, DTP, PTP
    If service_level missing or not allowed -> return []
    """
    transport_mode = (transport_mode or "").upper()
    service_level = (service_level or "").upper() if service_level else None

    allowed = {"DTD", "PTD", "DTP", "PTP"}

    if not service_level or service_level not in allowed:
        return []

    if transport_mode == "AIR":
        if service_level == "DTD":
            return build_air_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        if service_level == "DTP":
            return build_air_dtp_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        if service_level == "PTD":
            return build_air_ptd_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        if service_level == "PTP":
            return build_air_ptp_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        return []

    if transport_mode == "SEA":
        if service_level == "DTD":
            return build_sea_dtd_milestones(milestones_list, milestone_collection, dates, delivery_buffer_days)
        if service_level == "DTP":
            return build_sea_dtp_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        if service_level == "PTD":
            return build_sea_ptd_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        if service_level == "PTP":
            return build_sea_ptp_milestones(service_level, milestones_list, milestone_collection, dates, delivery_buffer_days)
        return []

    return []


# def extract_arrival_departure_from_milestones(milestones):
#     arrival_date = None
#     departure_date = None

#     for m in milestones:
#         field = m.get("customField")

#         # Only ETD (planned departure)
#         if field == "ETD Custom":
#             departure_date = m.get("plannedDate")

#         # Only ETA (planned arrival)
#         if field == "ETA Custom":
#             arrival_date = m.get("plannedDate")

#     return arrival_date, departure_date

# ============================================================
# NEW STRICT REFORMED MILESTONES (COMPLETELY SEPARATE LOGIC)
# ============================================================
def build_milestones_reformed(
    transport_mode: str,
    service_level: str,
    customized_fields: List[Dict]
) -> List[Dict]:

    transport_mode = (transport_mode or "").upper()
    service_level = (service_level or "").upper()

    if not transport_mode or not service_level:
        return []

    # ---------------------------------
    # Extract planned & actual maps
    # ---------------------------------
    actual_map = {}
    planned_map = {}
#     PLANNED_FIELD_MAP = {
#     # AIR
#     "ATD Custom": "ETD Custom",
#     "ATA Custom": "ETA Custom",
#     "Delivered": "Est. Delivery",
#     "Gate In": "Gate In",

#     # SEA
#     "ATD Custom": "ETD Custom",
#     "ATA Custom": "ETA Custom",
#     "Loaded": "Loaded",
#     "Discharged": "Discharged",
#     "Gate In Rail": "Gate In Rail",
#     "ATA Rail": "ATA Rail",
# }
    # PLANNED_FIELD_MAP = {

    #     # AIR EXPORT
    #     "ATD Custom": "ETD Custom",
    #     "ATA Custom": "ETA Custom",
    #     "Gate In": "Gate In",
    #     "Picked": "Pick Date",
    #     "Delivered": "Delivery",

    #     # SEA IMPORT
    #     "Loaded": "Load Date",
    #     "Discharged": "Discharge Date",
    #     "Gate In Rail": "Gate In Rail",
    #     "ATA Rail": "ETA Rail",
    # }
    
#     PLANNED_FIELD_MAP = {

#     # Common ETD / ETA anchors (AIR + SEA)
#     "ATD Custom": "ETD Custom",
#     "ATA Custom": "ETA Custom",

#     # AIR flows (Import / Export)
#     "Picked": "Pick Date",
#     "Gate In": "Gate In",
#     "Delivered": "Delivery",

#     # SEA flows (Import / Export)
#     "Loaded": "Load Date",
#     "Discharged": "Discharge Date",
#     "Gate In Rail": "Gate In Rail",
#     "ATA Rail": "ETA Rail",
# }

    PLANNED_FIELD_MAP = {

        "ATD Custom": "ETD Custom",
        "ATA Custom": "ETA Custom",

        "Picked": "Pick Date",
        "Gate In": "Gate In",

        "Delivered": "Delivery",

        "Loaded": "Load Date",
        "Discharged": "Discharge Date",
        "Gate In Rail": "Gate In Rail",
        "ATA Rail": "ETA Rail",
    }

    
    for field in customized_fields:
        key = safe_text(field.get("Key"))
        value = safe_text(field.get("Value"))

        # Ignore empty keys or empty values
        if not key or not value:
            continue

        key = key.replace("( A )", "(A)").replace("( M )", "(M)").strip()

        # -----------------------------
        # ETD / ETA planned anchors
        # -----------------------------
        if key.endswith("(A)") and key.startswith("ETD Custom"):
            planned_map["ETD Custom"] = value
            continue

        if key.endswith("(A)") and key.startswith("ETA Custom"):
            planned_map["ETA Custom"] = value
            continue

        # -----------------------------
        # Actual milestones
        # -----------------------------
        if key.endswith("(A)"):
            clean = key.replace("(A)", "").strip()
            actual_map[clean] = value
            continue

  
        
        if key.endswith("(M)"):
            clean = key.replace("(M)", "").strip()

        # AIR Picked is actual, not planned
            if clean == "Picked":
                actual_map[clean] = value
            else:
                clean = clean.replace("Est.", "").strip()
                planned_map[clean] = value

    # for field in customized_fields:
    #     key = safe_text(field.get("Key"))
    #     value = safe_text(field.get("Value"))

    #     if not key:
    #         continue

    #     # Actual fields
    #     if key.endswith("(A)"):
    #         clean = key.replace("(A)", "").strip()
    #         actual_map[clean] = value

    #     # Planned fields
    #     # if key.endswith("(M)"):
    #     #     clean = key.replace("(M)", "").replace("Est. ", "").strip()
    #     #     planned_map[clean] = value
    #     if "(M)" in key:
    #         clean = key.replace("(M)", "")
    #         clean = clean.replace("( M )", "")
    #         clean = clean.replace("Est.", "")
    #         clean = clean.strip()
    #         planned_map[clean] = value

    # ---------------------------------
    # Strict Lifecycle Sequences
    # ---------------------------------

    SEQUENCES = {

        # ====================================================
        # ======================= AIR ========================
        # ====================================================

        ("AIR", "DTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Picked", "Picked up"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
            ("Delivered", "Delivered"),
        ],

        ("AIR", "DTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Picked", "Picked up"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
        ],

        ("AIR", "PTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
            ("Delivered", "Delivered"),
        ],

        ("AIR", "PTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
        ],

        # ====================================================
        # ======================= SEA ========================
        # ====================================================

        ("SEA", "DTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
            ("Delivered", "Delivered"),
        ],

        ("SEA", "DTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
        ],

        ("SEA", "PTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
            ("Delivered", "Delivered"),
        ],

        ("SEA", "PTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
            ("Delivered", "Delivered"), 
        ],
    }

    sequence = SEQUENCES.get((transport_mode, service_level), [])
    milestones = []

    for cf_key, label in sequence:
        # actual = actual_map.get(cf_key)
        # planned = planned_map.get(cf_key)
        actual = actual_map.get(cf_key)

        # get correct planned key
        planned_key = PLANNED_FIELD_MAP.get(cf_key, cf_key)
        planned = planned_map.get(planned_key)

        delay = None
        if actual and planned:
            delay = calculate_delay_days(planned, actual)

        status = "Completed" if actual else "Pending"

        milestones.append({
            "eventStatus": label,
            "customField": cf_key,
            "plannedDate": planned,
            "actualDate": actual,
            "status": status,
            "delay": delay
        })

    return milestones





# ---------------------------
# Derived Statuses from Milestones
# ---------------------------
def derive_statuses_from_milestones(milestones_list: List[Dict]):
    """
    Derive high-level statuses based on milestone data.
    Returns both a list of statuses and a primary_status string.
    """
    statuses = set()
    milestone_map = {m["eventStatus"]: m for m in milestones_list if "eventStatus" in m}
    primary_status = "Active"

    # Delivered
    delivered = milestone_map.get("Delivered", {}).get("actualDate") or milestone_map.get("Delivered", {}).get("actualDate")
    if delivered:
        statuses.add("Delivered")
        primary_status = "Delivered"
    else:
        statuses.add("Active")

    # If ETA planned+actual present -> ETA Changed / Delayed
    for ev, item in milestone_map.items():
        planned = item.get("plannedDate")
        actual = item.get("actualDate")
        if planned and actual:
            try:
                p_dt = parse_iso_dt(planned)
                a_dt = parse_iso_dt(actual)
                if p_dt and a_dt and a_dt > p_dt:
                    statuses.add("Delayed")
                    if primary_status != "Delivered":
                        primary_status = "Delayed"
            except Exception:
                pass

    return list(statuses), primary_status

# ---------------------------
# XML payload builders
# ---------------------------
# def build_shipment_xml(shipment_id: str) -> str:
#     """Builds XML payload for shipment data."""
#     return f"""
# <UniversalShipmentRequest xmlns="http://www.cargowise.com/Schemas/Universal/2011/11" version="1.1">
#     <ShipmentRequest>
#         <DataContext>
#             <DataTargetCollection>
#                 <DataTarget>
#                     <Type>ForwardingShipment</Type>
#                     <Key>{shipment_id}</Key>
#                 </DataTarget>
#             </DataTargetCollection>
#         </DataContext>
#     </ShipmentRequest>
# </UniversalShipmentRequest>
# """.strip()


# def build_shipment_xml(shipment_id: str) -> str:
#     return f"""
# <UniversalShipmentRequest xmlns="http://www.cargowise.com/Schemas/Universal/2011/11" version="1.1">
#     <ShipmentRequest>
#         <DataContext>
#             <DataTargetCollection>
#                 <DataTarget>
#                     <Type>ForwardingShipment</Type>
#                     <Key>{shipment_id}</Key>
#                 </DataTarget>
#             </DataTargetCollection>

#             <Company>
#                 <Code>VWT</Code>
#             </Company>

#             <DataProvider>GWSTRVWR</DataProvider>
#             <EnterpriseID>GWS</EnterpriseID>
#             <ServerID>TR2</ServerID>

#         </DataContext>
#     </ShipmentRequest>
# </UniversalShipmentRequest>
# """.strip()

# def build_documents_xml(shipment_id: str) -> str:
#     """Builds XML payload for document data."""
#     return f"""
# <UniversalDocumentRequest xmlns="http://www.cargowise.com/Schemas/Universal/2011/11" version="1.1">
#     <DocumentRequest>
#         <DataContext>
#             <DataTargetCollection>
#                 <DataTarget>
#                     <Type>ForwardingShipment</Type>
#                     <Key>{shipment_id}</Key>
#                 </DataTarget>
#             </DataTargetCollection>
#         </DataContext>
#         <ReturnDocumentDescriptionsOnly>true</ReturnDocumentDescriptionsOnly>
#     </DocumentRequest>
# </UniversalDocumentRequest>
# """.strip()

def build_shipment_xml(shipment_id: str) -> str:
    return f"""
<UniversalShipmentRequest xmlns="http://www.cargowise.com/Schemas/Universal/2011/11" version="1.1">
    <ShipmentRequest>
        <DataContext>
            <DataTargetCollection>
                <DataTarget>
                    <Type>ForwardingShipment</Type>
                    <Key>{shipment_id}</Key>
                </DataTarget>
            </DataTargetCollection>

            <Company>
                <Code>VWT</Code>
            </Company>

            <DataProvider>GWSTRVWR</DataProvider>
            <EnterpriseID>GWS</EnterpriseID>
            <ServerID>TR2</ServerID>

        </DataContext>
    </ShipmentRequest>
</UniversalShipmentRequest>
""".strip()

# ---------------------------
# Fetch document data
# ---------------------------
# def fetch_documents_for_shipment(shipment_id: str) -> str:
#     """Fetch attached documents and return JSON string."""
#     xml_payload = build_documents_xml(shipment_id)
#     try:
#         response = requests.post(API_URL_TEST, 
#                                  headers=HEADERS, 
#                                  data=xml_payload, 
#                                  timeout=60,
#                                  verify=False, 
#                                 #  auth=HTTPBasicAuth(USERNAME, PASSWORD)
#                                  )
#         response.raise_for_status()
#         data = xmltodict.parse(response.text)

#         doc_collection = (
#             data.get("UniversalResponse", {})
#             .get("Data", {})
#             .get("UniversalEvent", {})
#             .get("Event", {})
#             .get("AttachedDocumentCollection", {})
#         )

#         if not doc_collection:
#             return json.dumps([])

#         docs = doc_collection.get("AttachedDocument", [])
#         if isinstance(docs, dict):
#             docs = [docs]

#         formatted_docs = []
#         for doc in docs:
#             formatted_docs.append(
#                 {
#                     "FileName": doc.get("FileName"),
#                     "Type": doc.get("Type", {}),
#                     "DocumentID": doc.get("DocumentID"),
#                     "FileSizeInBytes": doc.get("FileSizeInBytes"),
#                     "IsPublished": doc.get("IsPublished"),
#                     "SaveDateUTC": doc.get("SaveDateUTC"),
#                     "SavedBy": doc.get("SavedBy", {}),
#                 }
#             )

#         return json.dumps(formatted_docs, indent=2)

#     except Exception as e:
#         print(f"❌ Error fetching documents for {shipment_id}: {e}")
#         return json.dumps([])

def build_documents_xml(shipment_id: str) -> str:
    return f"""
<UniversalDocumentRequest xmlns="http://www.cargowise.com/Schemas/Universal/2011/11" version="1.1">
    <DocumentRequest>
        <DataContext>
            <DataTargetCollection>
                <DataTarget>
                    <Type>ForwardingShipment</Type>
                    <Key>{shipment_id}</Key>
                </DataTarget>
            </DataTargetCollection>

            <Company>
                <Code>VWT</Code>
            </Company>

            <DataProvider>GWSTRVWR</DataProvider>
            <EnterpriseID>GWS</EnterpriseID>
            <ServerID>TR2</ServerID>

        </DataContext>

        <ReturnDocumentDescriptionsOnly>true</ReturnDocumentDescriptionsOnly>

    </DocumentRequest>
</UniversalDocumentRequest>
""".strip()

# ---------------------------
# DB helpers (ETA/Actual fetch)
# ---------------------------
def fetch_eta_and_etd(shipment_id: str):
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("""
            SELECT currentETA, updatedETA, currentETD, updatedETD
            FROM cargowise_containers_new
            WHERE JS_UniqueConsignRef = %s
            LIMIT 1
        """, (shipment_id,))
        row = cursor.fetchone()
        if row:
            return (
                True,
                row.get("currentETA"),
                row.get("updatedETA"),
                row.get("currentETD"),
                row.get("updatedETD"),
            )
    except Exception as e:
        print(f"⚠️ DB fetch ETA/ETD failed for {shipment_id}: {e}")
    finally:
        cursor.close()
        conn.close()
    return (False, None, None, None, None)

def fetch_actuals(shipment_id: str):
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor(dictionary=True)
    try:
        cursor.execute("""
            SELECT currentActualArrival, updatedActualArrival,
                   currentActualDeparture, updatedActualDeparture
            FROM cargowise_containers_new
            WHERE JS_UniqueConsignRef = %s LIMIT 1
        """, (shipment_id,))
        row = cursor.fetchone()
        if row:
            return (
                True,
                row.get("currentActualArrival"),
                row.get("updatedActualArrival"),
                row.get("currentActualDeparture"),
                row.get("updatedActualDeparture")
            )
    except Exception:
        pass
    finally:
        cursor.close()
        conn.close()

    return (False, None, None, None, None)

# ---------------------------
# Parse shipment object (full mapping + documents support)
# ---------------------------
def parse_shipment_obj(shipment_id: str, shipment: Dict, documents_json: str):
         
    shipment = safe_dict(shipment)
    subshipment = safe_dict(
        shipment.get("SubShipmentCollection", {}).get("SubShipment")
        or shipment.get("SubShipment")
        or {}
    )
    if isinstance(subshipment, list):
        subshipment = subshipment[0] if subshipment else {}

    # Milestone
    service_level_codes = extract_service_level_code(shipment, subshipment)
    print(f"🧾 ServiceLevel Codes for {shipment_id}: {service_level_codes}")

    # Gather customized fields from both levels (single source of truth)
    customized_fields = []
    for level in [shipment, subshipment]:
        cf = level.get("CustomizedFieldCollection", {}).get("CustomizedField")
        if cf:
            if isinstance(cf, list):
                customized_fields.extend(cf)
            elif isinstance(cf, dict):
                customized_fields.append(cf)

    # ---------------------------
    # Extract raw ACTUAL ARRIVAL / DEPARTURE from CustomizedFields (ATA/ATD)
    # ---------------------------
    actual_departure_raw = None
    actual_arrival_raw = None

    # Also extract ETA/ETD custom here (Q1 = A — only from CustomizedFields)
    eta_custom = None
    etd_custom = None

    
    
    # for field in customized_fields:
    #     key = safe_text(field.get("Key"))
    #     value = safe_text(field.get("Value"))

    #     if not key:
    #         continue

    # # Normalize spacing
    #     key = key.replace("( A )", "(A)").strip()

    #     # Match ETA Custom regardless of (A)
    #     if key.startswith("ETA Custom"):
    #         eta_custom = value

    #     # Match ETD Custom regardless of (A)
    #     if key.startswith("ETD Custom"):
    #         etd_custom = value

    #     # Actuals
    #     if key.startswith("ATA Custom"):
    #         actual_arrival_raw = value

    #     if key.startswith("ATD Custom"):
    #         actual_departure_raw = value






    for field in customized_fields:
        key = safe_text(field.get("Key"))
        value = safe_text(field.get("Value"))

        if not key or not value:
            continue

        # Normalize spacing like "ETA Custom (A)"
        key = key.replace("( A )", "(A)").strip()

        # -------------------------------
        # Planned Dates (ONLY use (A) version)
        # -------------------------------
        if key == "ETA Custom(A)":
            eta_custom = value
            continue

        if key == "ETD Custom(A)":
            etd_custom = value
            continue

        # -------------------------------
        # Actual Dates
        # -------------------------------
        if key == "ATA Custom(A)":
            actual_arrival_raw = value
            continue

        if key == "ATD Custom(A)":
            actual_departure_raw = value
            continue
        
    
    

    # Ensure empty strings become None
    if eta_custom == "":
        eta_custom = None
    if etd_custom == "":
        etd_custom = None
    if actual_arrival_raw == "":
        actual_arrival_raw = None
    if actual_departure_raw == "":
        actual_departure_raw = None

    transport_mode = (
        get_value(shipment, ["TransportMode", "Code"])
        or get_value(subshipment, ["TransportMode", "Code"])
        or ""
    ).upper()
    
    print("DEBUG MODE:", transport_mode)
    print("DEBUG SERVICE:", service_level_codes)  

    # Extract milestones relevant to the detected mode
    milestones_list = extract_milestones_from_customized_fields(customized_fields, transport_mode)
    milestones_json = json.dumps(milestones_list if milestones_list else [])

    # derived_statuses, primary_status = derive_statuses_from_milestones(milestones_list)
    # print(f"📊 Derived Statuses for {shipment_id}: {', '.join(derived_statuses) if derived_statuses else 'None'}")
    # print(f"🏷️ Primary Status for {shipment_id}: {primary_status}")

    if milestones_list:
        print(f"🚢 Extracted {len(milestones_list)} milestones for {shipment_id} ({transport_mode})")
    else:
        print(f"⚠️ No milestones found for {shipment_id} ({transport_mode})")

    print(f"🧩 Transport Mode for {shipment_id}: {transport_mode}")
    print(f"🧩 Found {len(customized_fields)} customized fields")
    if len(milestones_list) == 0:
        print("🛑 Debug Dump of Custom Fields:")
        for f in customized_fields:
            print(f.get("Key"), ":", f.get("Value"))

    # Helper for nested path resolution
    def try_paths(*path_lists):
        for p in path_lists:
            val = get_value(shipment, p) if p and p[0] != "subshipment" else get_value(subshipment, p[1:])
            if val:
                return val
        return None

    # ---------------------------
    # Waybill / Booking / Consignment IDs
    # ---------------------------
    waybill_type = get_value(subshipment.get("WayBillType") or shipment.get("WayBillType") or {}, ["Description"])
    waybill_number = first_non_null(
        safe_text(subshipment.get("WayBillNumber")),
        get_value(shipment, ["WayBillNumber"]),
        get_value(subshipment, ["BillNumber"]),
    )
    JS_HouseBill = waybill_number if waybill_type == "House Waybill" else waybill_number
    waybill_code = get_value(shipment.get("WayBillType") or subshipment.get("WayBillType") or {}, ["Code"])
    masterBillNumber = get_value(shipment, ["WayBillNumber"]) if waybill_code == "MWB" else None

    if transport_mode == "AIR":
        # For air, booking reference = Air Waybill number
        JS_BookingReference = first_non_null(
            safe_text(shipment.get("WayBillNumber")),
            get_value(subshipment, ["WayBillNumber"]),
            None
        )
    else:
        # For sea, use carrier booking reference as usual
        JS_BookingReference = first_non_null(
            safe_text(shipment.get("BookingConfirmationReference")),
            get_value(subshipment, ["BookingConfirmationReference"]),
            safe_text(shipment.get("CarrierBookingReference")),
            get_value(subshipment, ["CarrierBookingReference"]),
            safe_text(shipment.get("BookingReference")),
            get_value(subshipment, ["BookingReference"]),
        )

    # ---------------------------
    # Organization Addresses
    # ---------------------------
    company_code = consignee_id = consignee = deliverto = pickupfrom = shipper_id = shipper = None
    addr_collection = safe_list(
        subshipment.get("OrganizationAddressCollection", {}).get("OrganizationAddress")
        or shipment.get("OrganizationAddressCollection", {}).get("OrganizationAddress")
    )

    for addr in addr_collection:
        addr_type = safe_text(addr.get("AddressType"))
        if addr_type == "ConsigneeDocumentaryAddress":
            company_code = first_non_null(company_code, safe_text(addr.get("OrganizationCode")))
            consignee_id = first_non_null(consignee_id, safe_text(addr.get("OrganizationCode")))
            consignee = first_non_null(consignee, safe_text(addr.get("CompanyName")))
            deliverto = first_non_null(deliverto, format_address(addr))
        if addr_type in ["ConsignorDocumentaryAddress", "SendersLocalClient", "SendersDocumentaryAddress"]:
            shipper_id = first_non_null(shipper_id, safe_text(addr.get("OrganizationCode")))
            pickupfrom = first_non_null(pickupfrom, format_address(addr))
            shipper = shipper or json.dumps(
                {
                    "shipperid": shipper_id,
                    "shippername": safe_text(addr.get("CompanyName")),
                    "address": format_address(addr),
                }
            )

    consignee = consignee or safe_text(shipment.get("Consignee") or subshipment.get("Consignee"))
    deliverto = deliverto or format_address(subshipment.get("DeliveryAddress") or shipment.get("DeliveryAddress"))

    # ---------------------------
    # Ports & Trade Type
    # ---------------------------
    JS_RL_NKOrigin = format_port(subshipment.get("PortOfOrigin") or shipment.get("PortOfOrigin"))
    JS_RL_NKDestination = format_port(subshipment.get("PortOfDestination") or shipment.get("PortOfDestination"))

    if JS_RL_NKOrigin or JS_RL_NKDestination:
        def extract_code(port):
            if port and "(" in port:
                code = port.split("(")[-1].rstrip(")")
                return code[:2].upper() if len(code) >= 2 else None
            return None

        origin_country = extract_code(JS_RL_NKOrigin)
        destination_country = extract_code(JS_RL_NKDestination)

        if origin_country == "US":
            trade_type = "Export"
        elif destination_country == "US":
            trade_type = "Import"
        else:
            trade_type = "CrossTrade"
    else:
        trade_type = None

    # ---------------------------
    # Containers
    # ---------------------------
    containers = safe_list(
        safe_dict(subshipment.get("ContainerCollection") or shipment.get("ContainerCollection") or {}).get("Container")
    )
    if isinstance(containers, dict):
        containers = [containers]

    container_details = []

    # for c in containers:
    #     c = safe_dict(c)

    #     total_weight = get_value(c, ["TotalWeight"])
    #     weight_unit = get_value(c, ["WeightUnit", "Code"]) or "KG"

    #     container_details.append({
    #         "containerNumber": safe_text(c.get("ContainerNumber")),
    #         "shipmentNumber": shipment_id,
    #         "sealNumber": first_non_null(
    #             get_value(c, ["Seal"]),
    #             get_value(c, ["SealNumber"])
    #         ),
    #         "containerType": get_value(c, ["ContainerType", "Code"]),
    #         "weight": f"{total_weight} {weight_unit}" if total_weight else None
    #     })
    
    shipment_total_weight = get_value(shipment, ["TotalWeight"])
    shipment_weight_unit = get_value(shipment, ["WeightUnit", "Code"]) or "KG"

    for c in containers:
        c = safe_dict(c)

        container_details.append({
            "containerNumber": safe_text(c.get("ContainerNumber")),
            "shipmentNumber": shipment_id,
            "sealNumber": first_non_null(
                get_value(c, ["Seal"]),
                get_value(c, ["SealNumber"])
            ),
            "containerType": get_value(c, ["ContainerType", "Code"]),
            "weight": (
                f"{shipment_total_weight} {shipment_weight_unit}"
                if shipment_total_weight else None
            )
        })


    container_count = first_non_null(
        get_value(subshipment, ["ContainerCount"]),
        get_value(shipment, ["ContainerCount"]),
        str(len([c for c in containers if c and safe_text(c.get("ContainerNumber"))])) if containers else None,
    )
    container_numbers_joined = ",".join(
        [safe_text(c.get("ContainerNumber")) for c in containers if safe_text(c.get("ContainerNumber"))]
    ) or None

    # ---------------------------
    # Carrier / Transport Info
    # ---------------------------
    transport_leg_data = shipment.get("TransportLegCollection", {}).get("TransportLeg")
    if isinstance(transport_leg_data, list):
        first_leg = safe_dict(transport_leg_data[0]) if transport_leg_data else {}
    else:
        first_leg = safe_dict(transport_leg_data)
    transport_leg = safe_dict(first_leg)
    carrier_info = safe_dict(
        transport_leg.get("Carrier") or shipment.get("Carrier") or {}
    )
    carrier_from_leg = get_value(first_leg, ["Carrier", "CompanyName"])

    carrier = first_non_null(
        safe_text(carrier_info.get("CompanyName")),
        safe_text(shipment.get("Carrier")),
        safe_text(shipment.get("CarrierName")),
        safe_text(shipment.get("TransportLegCarrier")),
        safe_text(carrier_from_leg),
    )

    # SCAC extraction (unchanged)
    scac_code = None
    scac_found_at = None

    def extract_scac_from_reg_list(reg_list):
        for reg in safe_list(reg_list):
            reg = safe_dict(reg)
            code = safe_text(get_value(reg, ["Type", "Code"])) or safe_text(reg.get("Code"))
            val = safe_text(reg.get("Value"))
            if code and code.strip().upper() == "CCC" and val:
                return val
        return None

    reg_block = safe_dict(carrier_info.get("RegistrationNumberCollection", {})).get("RegistrationNumber") \
                or carrier_info.get("RegistrationNumber")
    scac_code = extract_scac_from_reg_list(reg_block)
    if scac_code:
        scac_found_at = "carrier_info"

    if not scac_code:
        org_addrs = safe_list(
            safe_dict(shipment.get("OrganizationAddressCollection", {})).get("OrganizationAddress")
            or safe_dict(subshipment.get("OrganizationAddressCollection", {})).get("OrganizationAddress")
        )

        for addr in org_addrs:
            addr = safe_dict(addr)
            addr_type = safe_text(addr.get("AddressType", "")).lower()
            if "shippingline" in addr_type or "carrier" in addr_type:
                reg_block = safe_dict(addr.get("RegistrationNumberCollection", {})).get("RegistrationNumber")
                scac_code = extract_scac_from_reg_list(reg_block)
                if scac_code:
                    scac_found_at = f"OrganizationAddress ({addr_type})"
                    break

    if not scac_code:
        for addr in org_addrs:
            addr = safe_dict(addr)
            addr_type = safe_text(addr.get("AddressType", "")).lower()
            if "shippingline" in addr_type or "carrier" in addr_type:
                possible_code = safe_text(addr.get("OrganizationCode"))
                if possible_code and len(possible_code.strip()) in [3, 4, 5]:
                    scac_code = possible_code.strip()
                    scac_found_at = f"OrganizationCode ({addr_type})"
                    break

    print(f"🚢 SCAC extracted for {shipment_id}: {scac_code} (found at: {scac_found_at})")

    steamshipLine = first_non_null(
        safe_text(carrier_info.get("CompanyName")),
        safe_text(shipment.get("CarrierName")),
        safe_text(shipment.get("Carrier")),
    )
    carrier_code = first_non_null(
        safe_text(carrier_info.get("OrganizationCode")),
        safe_text(carrier_info.get("OrganizationId")),
        safe_text(shipment.get("CarrierCode")),
    )

    # ---------------------------
    # Extract all OrderReferences properly
    # ---------------------------
    order_ref_values = []

    local_proc = safe_dict(subshipment.get("LocalProcessing", {}))
    order_collection = safe_dict(local_proc.get("OrderNumberCollection", {}))
    order_numbers = safe_list(order_collection.get("OrderNumber"))

    for order in order_numbers:
        ref = safe_text(safe_dict(order).get("OrderReference"))
        if ref:
            order_ref_values.append(ref)

    if not order_ref_values:
        shipment_local_proc = safe_dict(shipment.get("LocalProcessing", {}))
        shipment_order_collection = safe_dict(shipment_local_proc.get("OrderNumberCollection", {}))
        shipment_order_numbers = safe_list(shipment_order_collection.get("OrderNumber"))
        for order in shipment_order_numbers:
            ref = safe_text(safe_dict(order).get("OrderReference"))
            if ref:
                order_ref_values.append(ref)

    order_ref_combined = ", ".join(order_ref_values) if order_ref_values else None

    if order_ref_combined:
        print(f"✅ Found {len(order_ref_values)} OrderReference(s) for {shipment_id}: {order_ref_combined}")
    else:
        print(f"⚠️ No OrderReference found for Shipment_ID: {shipment_id}")

    # ---------------------------
    # Milestones (from MilestoneCollection, still used for other calculations & milestones_new)
    # ---------------------------
    milestones = safe_list(
        shipment.get("MilestoneCollection", {}).get("Milestone")
        or shipment.get("Milestone")
        or subshipment.get("MilestoneCollection", {}).get("Milestone")
        or []
    )

    # Initialize several fallback date variables (they may remain None)
    dep_date = arrival_date = etaAtDestination = etaAtTerminal = confirmedOnBoardDate = vesselArrivedDate = dischargedDate = emptyReturnedDate = None

    # ---------------------------
    # Q1 = A : arrival_date & dep_date MUST come ONLY from CustomizedFields (ETA Custom / ETD Custom)
    # ---------------------------
    # arrival_date = eta_custom or None
    # dep_date = etd_custom or None
    # arrival_date = current_eta
    # dep_date = current_etd
    # ---------------------------
    # ETA/ETD history handling (Q1 = A) using only ETA Custom / ETD Custom
    # ---------------------------
    exists_in_db, current_eta, updated_eta, current_etd, updated_etd = fetch_eta_and_etd(shipment_id)

    # Normalize empty strings to None
    current_eta = current_eta if current_eta not in ("", None) else None
    updated_eta = updated_eta if updated_eta not in ("", None) else None
    current_etd = current_etd if current_etd not in ("", None) else None
    updated_etd = updated_etd if updated_etd not in ("", None) else None

    # First-time insertion: lock both current and updated to the provided customized values (if present)
    if not exists_in_db:
        current_eta = eta_custom or current_eta
        updated_eta = current_eta  # snapshot on first-seen
        current_etd = etd_custom or current_etd
        updated_etd = current_etd  # snapshot on first-seen
    else:
        # Existing shipment -> only update current values when they change; keep updated as original snapshot
        if eta_custom and eta_custom != current_eta:
            if not updated_eta:
                updated_eta = current_eta
            print(f"🕓 ETA changed for {shipment_id}: {current_eta} → {eta_custom}")
            current_eta = eta_custom

        if etd_custom and etd_custom != current_etd:
            if not updated_etd:
                updated_etd = current_etd
            print(f"🚢 ETD changed for {shipment_id}: {current_etd} → {etd_custom}")
            current_etd = etd_custom

 
    # ---------------------------
    # Actual Arrival / Actual Departure Logic (Q2 = A) using only ATA Custom / ATD Custom
    # ---------------------------
    exists_actual, cur_act_arr, upd_act_arr, cur_act_dep, upd_act_dep = fetch_actuals(shipment_id)

    # Normalize empties
    cur_act_arr = cur_act_arr if cur_act_arr not in ("", None) else None
    upd_act_arr = upd_act_arr if upd_act_arr not in ("", None) else None
    cur_act_dep = cur_act_dep if cur_act_dep not in ("", None) else None
    upd_act_dep = upd_act_dep if upd_act_dep not in ("", None) else None

    # If first time or snapshot missing -> lock snapshot to the first actual we see
    if actual_arrival_raw:
        if not exists_actual or upd_act_arr is None:
            upd_act_arr = actual_arrival_raw
            cur_act_arr = actual_arrival_raw
        else:
            if actual_arrival_raw != cur_act_arr:
                cur_act_arr = actual_arrival_raw

    if actual_departure_raw:
        if not exists_actual or upd_act_dep is None:
            upd_act_dep = actual_departure_raw
            cur_act_dep = actual_departure_raw
        else:
            if actual_departure_raw != cur_act_dep:
                cur_act_dep = actual_departure_raw

    print(f"🗓️ For {shipment_id}: currentETA={current_eta}, updatedETA={updated_eta}, currentETD={current_etd}, updatedETD={updated_etd}")
    arrival_date = current_eta
    dep_date = current_etd  
    vesselArrivedDate = cur_act_arr
    # ---------------------------
    # Delay Calculation (snapshots)
    # ---------------------------
    # delay_arrival = calculate_delay_days(updated_eta, current_eta)
    # delay_departure = calculate_delay_days(updated_etd, current_etd)
    # delay_actual_arrival = calculate_delay_days(upd_act_arr, cur_act_arr)
    # delay_actual_departure = calculate_delay_days(upd_act_dep, cur_act_dep)

    # if delay_arrival is not None:
    #     print(f"⏰ Arrival delay for {shipment_id}: {delay_arrival} day(s)")
    # else:
    #     print(f"⏰ Arrival delay for {shipment_id}: None (insufficient dates)")

    # if delay_departure is not None:
    #     print(f"🕓 Departure delay for {shipment_id}: {delay_departure} day(s)")
    # else:
    #     print(f"🕓 Departure delay for {shipment_id}: None (insufficient dates)")

    # if delay_actual_arrival is not None:
    #     print(f"✅ Actual arrival delay for {shipment_id}: {delay_actual_arrival} day(s)")
    # else:
    #     print(f"✅ Actual arrival delay for {shipment_id}: None (insufficient dates)")

    # if delay_actual_departure is not None:
    #     print(f"✅ Actual departure delay for {shipment_id}: {delay_actual_departure} day(s)")
    # else:
    #     print(f"✅ Actual departure delay for {shipment_id}: None (insufficient dates)")

    # ---------------------------
    # Fallback: use Milestones for other fields if DateCollection not used for ETA/ETD
    # ---------------------------
    for ms in milestones:
        desc = safe_text(ms.get("Description")) or safe_text(ms.get("Type"))
        if desc == "Departure from First Load Port":
            dep_date = dep_date or get_value(ms, ["ActualDate"]) or get_value(ms, ["EstimatedDate"])
        elif desc == "Arrival at Final Discharge Port":
            arrival_date = arrival_date or get_value(ms, ["EstimatedDate"]) or get_value(ms, ["ActualDate"])
            etaAtDestination = etaAtDestination or arrival_date
        elif desc == "Arrival at Load Port Terminal":
            etaAtTerminal = etaAtTerminal or get_value(ms, ["EstimatedDate"]) or get_value(ms, ["ActualDate"])
        elif desc == "Confirmed On Board":
            confirmedOnBoardDate = confirmedOnBoardDate or get_value(ms, ["ActualDate"])
        # elif desc == "Vessel Arrived":
        #     vesselArrivedDate = vesselArrivedDate or get_value(ms, ["ActualDate"])
        elif desc == "Discharged":
            dischargedDate = dischargedDate or get_value(ms, ["ActualDate"])
        elif desc == "Empty Returned":
            emptyReturnedDate = emptyReturnedDate or get_value(ms, ["ActualDate"])

    # Data sources / console / JS_PK
    datasources = safe_list(
        shipment.get("DataContext", {}).get("DataSourceCollection", {}).get("DataSource")
        or shipment.get("DataSourceCollection", {}).get("DataSource")
        or []
    )
    JSPK = None
    for ds in datasources:
        ds_type = safe_text(ds.get("Type"))
        if ds_type == "ForwardingConsol" or safe_text(ds.get("Type")) == "ForwardingConsol":
            JSPK = first_non_null(safe_text(ds.get("Key")), safe_text(ds.get("Reference"))) or JSPK

    waybill_code = get_value(shipment.get("WayBillType") or subshipment.get("WayBillType") or {}, ["Code"])
    masterBillNumber = masterBillNumber or (get_value(shipment, ["WayBillNumber"]) if waybill_code == "MWB" else None)
    
    
    
    
    # delay calculations
    
    
    
#     milestones_new_list = build_milestones_new(
#     transport_mode,
#     service_level_codes,
#     milestones_list,
#     milestones,
#     {
#         "currentETA": current_eta,
#         "updatedETA": updated_eta,
#         "currentETD": current_etd,
#         "updatedETD": updated_etd,
#         "currentActualArrival": cur_act_arr,
#         "updatedActualArrival": upd_act_arr,
#         "currentActualDeparture": cur_act_dep,
#         "updatedActualDeparture": upd_act_dep
#     },
#     delivery_buffer_days=4
# ) or []

# # helper to extract delays from milestones_new_list
#     def _find_delay(ev):
#         for m in milestones_new_list:
#             if (m.get("eventStatus") or "").lower() == ev.lower():
#                 return m.get("delay")
#         return None

#     sailed_delay = _find_delay("Sailed")
#     arrived_delay = _find_delay("Arrived") or _find_delay("Arrival at final destination")
#     discharged_delay = _find_delay("Discharged")
#     delivered_delay = _find_delay("Delivered") or _find_delay("Delivered")




    milestones_new_list = build_milestones_new(
        transport_mode,
        service_level_codes,
        milestones_list,
        milestones,
        {
            "currentETA": current_eta,
            "updatedETA": updated_eta,
            "currentETD": current_etd,
            "updatedETD": updated_etd,
            "currentActualArrival": cur_act_arr,
            "updatedActualArrival": upd_act_arr,
            "currentActualDeparture": cur_act_dep,
            "updatedActualDeparture": upd_act_dep
        },
        delivery_buffer_days=4
    ) or []

    # helper to extract delays from milestones_new_list
    # def _find_delay(ev):
    #     for m in milestones_new_list:
    #         if (m.get("eventStatus") or "").lower() == ev.lower():
    #             return m.get("delay")
    #     return None

    # sailed_delay = _find_delay("Sailed")
    # arrived_delay = _find_delay("Arrived") or _find_delay("Arrival at final destination")
    # discharged_delay = _find_delay("Discharged")
    # delivered_delay = _find_delay("Delivered") or _find_delay("Delivered")
    
    


    # milestones_new_json = json.dumps(milestones_new_list)
    
    milestones_new_json = json.dumps(milestones_new_list, default=dt)
    milestones_reformed_list = build_milestones_reformed(
    transport_mode,
    service_level_codes,
    customized_fields
    )
    
    
    
   
    def derive_statuses(milestones, transport_mode, service_level, sequence_map):
        """
        Status rule:
        If last milestone in defined sequence is completed → Delivered
        Else → Active
        """

        key = (transport_mode, service_level)
        sequence = sequence_map.get(key, [])

        if not sequence:
            return "Active", ["Active"]

        # Last milestone in the defined flow
        last_event_name, _ = sequence[-1]

        # Find that milestone in generated list
        last_milestone = next(
            (m for m in milestones if m.get("customField") == last_event_name),
            None
        )

        if last_milestone and last_milestone.get("status") == "Completed":
            return "Delivered", ["Delivered"]

        return "Active", ["Active"]

    
    
    def _find_reformed_delay(ev):
        for m in milestones_reformed_list:
            if (m.get("eventStatus") or "").lower() == ev.lower():
                return m.get("delay")
        return None

    sailed_delay = _find_reformed_delay("Sailed") or _find_reformed_delay("Departed")
    arrived_delay = _find_reformed_delay("Arrived") or _find_reformed_delay("Arrival at final destination")
    discharged_delay = _find_reformed_delay("Discharged")
    delivered_delay = _find_reformed_delay("Delivered") or _find_reformed_delay("Delivered")


    milestones_reformed_json = json.dumps(milestones_reformed_list, default=dt) 
    SEQUENCES = {

        # ====================================================
        # ======================= AIR ========================
        # ====================================================

        ("AIR", "DTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Picked", "Picked up"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
            ("Delivered", "Delivered"),
        ],

        ("AIR", "DTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Picked", "Picked up"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
        ],

        ("AIR", "PTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
            ("Delivered", "Delivered"),
        ],

        ("AIR", "PTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Gate In", "Delivered to airline"),
            ("ATD Custom", "Departed"),
            ("ATA Transit", "Arrival at transit point"),
            ("ATD Transit", "Departure from transit point"),
            ("ATA Custom", "Arrival at final destination"),
        ],

        # ====================================================
        # ======================= SEA ========================
        # ====================================================

        ("SEA", "DTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
            ("Delivered", "Delivered"),
        ],

        ("SEA", "DTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
        ],

        ("SEA", "PTD"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
            ("Delivered", "Delivered"),
        ],

        ("SEA", "PTP"): [
            ("Opened", "Opened"),
            ("Carrier Booking", "Booked"),
            ("Loaded", "Loaded and delivered to port"),
            ("ATD Custom", "Sailed"),
            ("ATA Custom", "Arrived"),
            ("Discharged", "Discharged"),
            ("Gate In Rail", "Loaded on Rail"),
            ("ATA Rail", "Arrived at Rail"),
            ("Delivered", "Delivered"), 
        ],
    }
    
    primary_status, derived_statuses = derive_statuses(milestones_reformed_list ,  transport_mode,
    service_level_codes , SEQUENCES)
    
    latest_completed_delay, latest_completed_actualDate, latest_completed_event = \
    get_last_completed_event_in_sequence(
        milestones_reformed_list,
        transport_mode,
        service_level_codes,
        SEQUENCES
    )
    


    # ---------------------------
    # Build base record with all fields (preserve your original mapping)
    # ---------------------------
    base = {
        "latestStatus": first_non_null(safe_text(shipment.get("LatestStatus")), safe_text(subshipment.get("LatestStatus")), None),
        "JS_UniqueConsignRef": shipment_id,
        "masterBillNumber": masterBillNumber,
        "JS_HouseBill": JS_HouseBill,
        "JS_BookingReference": JS_BookingReference,
        "JS_PackingMode": first_non_null(get_value(shipment, ["ContainerMode", "Code"]), get_value(subshipment, ["ContainerMode", "Code"])),
        "scac_code": scac_code,
        "company_code": first_non_null(
            *[
                safe_text(addr.get("OrganizationCode"))
                for addr in safe_list(
                    subshipment.get("OrganizationAddressCollection", {}).get("OrganizationAddress")
                )
                if safe_text(addr.get("OrganizationCode"))
            ],
            *[
                safe_text(addr.get("OrganizationCode"))
                for addr in safe_list(
                    shipment.get("OrganizationAddressCollection", {}).get("OrganizationAddress")
                )
                if safe_text(addr.get("OrganizationCode"))
            ],
            get_value(shipment, ["DataContext", "Company", "Code"]),
            safe_text(subshipment.get("OrganizationCode")),
            safe_text(shipment.get("OrganizationCode")),
            None,
        ),
        "JS_RL_NKOrigin": JS_RL_NKOrigin,
        "JS_RL_NKDestination": JS_RL_NKDestination,
        "JS_TransportMode": first_non_null(get_value(shipment, ["TransportMode", "Code"]), get_value(subshipment, ["TransportMode", "Code"])),
        "JS_ScreeningStatus": first_non_null(get_value(shipment, ["ScreeningStatus", "Code"]), get_value(subshipment, ["ScreeningStatus", "Code"])),
        "JS_SystemLastEditTimeUtc": first_non_null(get_value(shipment, ["SystemLastEditTimeUtc"]), get_value(subshipment, ["SystemLastEditTimeUtc"])),
        "container_count": container_count,
        "container_numbers": container_numbers_joined,
        "actual_volume": first_non_null(get_value(shipment, ["TotalVolume"]), get_value(subshipment, ["TotalVolume"])),
        "dep_date": dep_date,
        "console": JSPK,
        "shipper_id": shipper_id,
        "order_ref" : order_ref_combined,
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "steamshipLine": steamshipLine,
        "etaAtTerminal": etaAtTerminal,
        "etaAtDestination": etaAtDestination,
        "confirmedOnBoardDate": confirmedOnBoardDate,
        "vesselArrivedDate": vesselArrivedDate,
        "dischargedDate": dischargedDate,
        "emptyReturnedDate": emptyReturnedDate,
        "isRailMove": safe_text(shipment.get("IsRailMove") or subshipment.get("IsRailMove")),
        "tradeType": trade_type,
        "equipmentType": first_non_null(get_value(containers[0] if containers else {}, ["ContainerType", "Code"]), get_value(subshipment, ["ContainerType", "Code"])),
        "status": safe_text(shipment.get("Status") or subshipment.get("Status")),
        "voyageNumber": first_non_null(safe_text(shipment.get("VoyageFlightNo")), safe_text(subshipment.get("VoyageFlightNo"))),
        "vessel": dump_json(first_non_null(shipment.get("Vessel"), subshipment.get("Vessel"))),
        "portOfLoading": first_non_null(get_value(shipment.get("PortOfLoading") or subshipment.get("PortOfLoading") or {}, ["Name"]), None),
        "originPort": dump_json(first_non_null(subshipment.get("PortOfOrigin"), shipment.get("PortOfOrigin"))),
        "portOfDischarge": first_non_null(get_value(shipment.get("PortOfDischarge") or subshipment.get("PortOfDischarge") or {}, ["Name"]), None),
        "destinationPort": dump_json(first_non_null(subshipment.get("PortOfDestination"), shipment.get("PortOfDestination"))),
        "terminalAtPortOfDischarge": dump_json(first_non_null(shipment.get("TerminalAtPortOfDischarge"), subshipment.get("TerminalAtPortOfDischarge"))),
        "terminalAtDestinationPort": dump_json(first_non_null(shipment.get("TerminalAtDestinationPort"), subshipment.get("TerminalAtDestinationPort"))),
        "location": first_non_null(safe_text(shipment.get("Location")), None),
        "currentLocation": dump_json(first_non_null(shipment.get("CurrentLocation"), subshipment.get("CurrentLocation"))),
        "lastKnownPosition": dump_json(first_non_null(shipment.get("LastKnownPosition"), subshipment.get("LastKnownPosition"))),
        "holds": dump_json(first_non_null(shipment.get("Holds"), subshipment.get("Holds"))),
        "history": dump_json(first_non_null(shipment.get("History"), subshipment.get("History"))),
        "JS_PK": JSPK,
        "JS_F3_NKPackType": first_non_null(
            get_value(
                (safe_list(subshipment.get("PackingLineCollection", {}).get("PackingLine")) or [{}])[0],
                ["PackType", "Code"],
            ),
            get_value(
                (safe_list(shipment.get("PackingLineCollection", {}).get("PackingLine")) or [{}])[0],
                ["PackType", "Code"],
            ),
        ),
        "arrival_date": arrival_date,
        "size": first_non_null(
            f"{safe_text(subshipment.get('TotalVolume'))} {safe_text(get_value(subshipment, ['TotalVolumeUnit', 'Code']))}" if subshipment.get("TotalVolume") else None,
            f"{safe_text(shipment.get('TotalVolume'))} {safe_text(get_value(shipment, ['TotalVolumeUnit', 'Code']))}" if shipment.get("TotalVolume") else None,
            None,
        ),
        "quantity": first_non_null(get_value(subshipment, ["OuterPacks"]), get_value(shipment, ["OuterPacks"])),
        "JS_GoodsDescription": first_non_null(get_value(subshipment, ["GoodsDescription"]), get_value(shipment, ["GoodsDescription"])),
        "JS_INCO": first_non_null(get_value(subshipment, ["ShipmentIncoTerm", "Code"]), get_value(shipment, ["ShipmentIncoTerm", "Code"])),
        "deliver_to": deliverto,
        "consignee": consignee,
        "pickup_from": pickupfrom,
        "shipper": shipper,
        "container_weight": None,
        "carrier": carrier,
        "JL_PackageCount": first_non_null(get_value(subshipment, ["OuterPacks"]), get_value(shipment, ["OuterPacks"])),
        "JL_Description": first_non_null(get_value(subshipment, ["GoodsDescription"]), get_value(shipment, ["GoodsDescription"])),
        "open_track": dump_json(first_non_null(shipment.get("OpenTrack"), subshipment.get("OpenTrack"))),
        "documents": documents_json,
        "created_at": datetime.now(timezone.utc).isoformat(),
        "updated_at": datetime.now(timezone.utc).isoformat(),
        "cargowise_error": None,
        "milestones" : milestones_json,
        "derived_statuses": json.dumps(derived_statuses),
        "primary_status": primary_status,
        "consignee_id": consignee_id,
        "currentETA": current_eta,
        "updatedETA": updated_eta,
        "currentETD": current_etd,
        "updatedETD": updated_etd,
        # "delay_arrival": delay_arrival,
        # "delay_departure": delay_departure,
        "delay_arrival": arrived_delay,
        "delay_departure": sailed_delay,
        "flight_vessel": first_non_null(
                get_value(shipment, ["VoyageFlightNo"]),
                get_value(subshipment, ["VoyageFlightNo"]),
        ),
        "currentActualArrival": cur_act_arr,
        "updatedActualArrival": upd_act_arr,
        "currentActualDeparture": cur_act_dep,
        "updatedActualDeparture": upd_act_dep,
        # "delay_actual_arrival": delay_actual_arrival,
        # "delay_actual_departure": delay_actual_departure,
        "delay_actual_arrival": arrived_delay,  # or discharged, depending on your choice
        "delay_actual_departure": sailed_delay,
        # "milestones_new": json.dumps(build_milestones_new(
        #     transport_mode,
        #     service_level_codes,
        #     milestones_list,
        #     milestones,
        #     {
        #         "currentETA": current_eta,
        #         "updatedETA": updated_eta,
        #         "currentETD": current_etd,
        #         "updatedETD": updated_etd,
        #         "currentActualArrival": cur_act_arr,
        #         "updatedActualArrival": upd_act_arr,
        #         "currentActualDeparture": cur_act_dep,
        #         "updatedActualDeparture": upd_act_dep
        #     },
        #     delivery_buffer_days=4 
        # )),

        "milestones_new" : milestones_new_json,
        "milestones_reformed": milestones_reformed_json,
        "containerDetails": json.dumps(container_details),
        "latest_completed_delay": latest_completed_delay,
        "latest_completed_actualDate": latest_completed_actualDate,
        "latest_completed_event": latest_completed_event,
    
    }
    
    base.update({
    "JL_PackageCount": first_non_null(
        get_value(subshipment, ["OuterPacks"]),
        get_value(shipment, ["OuterPacks"])
    ),

    "JL_ActualWeight": first_non_null(
        get_value(subshipment, ["TotalWeight"]),
        get_value(shipment, ["TotalWeight"])
    ),

    "JL_ActualWeightUQ": first_non_null(
        get_value(subshipment, ["WeightUnit", "Code"]),
        get_value(shipment, ["WeightUnit", "Code"])
    ),

    "JL_ActualVolume": first_non_null(
        get_value(subshipment, ["TotalVolume"]),
        get_value(shipment, ["TotalVolume"])
    ),

    "JL_UnitOfDimension": first_non_null(
        get_value(subshipment, ["VolumeUnit", "Code"]),
        get_value(shipment, ["VolumeUnit", "Code"])
    ),
})

    # ---------------------------
    # Build container-specific records
    # ---------------------------
   # ---------------------------
# Shipment-level container aggregation
# ---------------------------
    container_numbers = []
    container_types = []
    seal_numbers = []

    first_container = None

    for c in containers:
        c = safe_dict(c)

        num = safe_text(c.get("ContainerNumber"))
        if num:
            num = num.replace(" ", "").upper()
            container_numbers.append(num)
            if not first_container:
                first_container = c

        ctype = get_value(c, ["ContainerType", "Code"])
        if ctype:
            container_types.append(ctype)

        seal = first_non_null(
            get_value(c, ["Seal"]),
            get_value(c, ["SealNumber"])
        )
        if seal:
            seal_numbers.append(seal)

    # ---------------------------
    # Start from FULL base (important)
    # ---------------------------
    rec = dict(base)

    # ---------------------------
    # Populate container-derived fields
    # ---------------------------
    if first_container:
        rec.update({
            "JC_ContainerNum": None,   # shipment-level → always NULL
            "JC_SealNum": ",".join(set(seal_numbers)) if seal_numbers else None,
            "RC_Code": ",".join(set(container_types)) if container_types else None,

            "JL_Length": first_non_null(
                get_value(first_container, ["TotalLength"]),
                get_value(subshipment, ["TotalLength"]),
                get_value(shipment, ["TotalLength"]),
            ),
            "JL_Height": first_non_null(
                get_value(first_container, ["TotalHeight"]),
                get_value(subshipment, ["TotalHeight"]),
                get_value(shipment, ["TotalHeight"]),
            ),
            "JL_Width": first_non_null(
                get_value(first_container, ["TotalWidth"]),
                get_value(subshipment, ["TotalWidth"]),
                get_value(shipment, ["TotalWidth"]),
            ),
            
            "container_weight": first_non_null(
                f"{get_value(first_container, ['WeightCapacity'])} {get_value(first_container, ['WeightUnit', 'Code'])}".strip(),
                f"{get_value(subshipment, ['WeightCapacity'])} {get_value(subshipment, ['WeightUnit', 'Code'])}".strip(),
                None,
            ),
        })
    else:
        # No valid containers at all
        rec.update({
            "JC_ContainerNum": None,
            "JC_SealNum": None,
            "RC_Code": None,
            "JL_Length": None,
            "JL_Height": None,
            "JL_Width": None,
            "container_weight": None,
        })
    

    # =============================
    # DIMENSION UNIT ASSIGNMENT
    # =============================
    if transport_mode == "SEA":
        if first_container:
            dim_unit = "FT"   # SEA FCL containers use feet
        else:
            dim_unit = "CM"   # SEA LCL uses centimeters
    elif transport_mode == "AIR":
        dim_unit = None       # Air has no container dims
    else:
        dim_unit = None

    rec.update({
        "unit_length": dim_unit,
        "unit_width": dim_unit,
        "unit_height": dim_unit,
    })

    # ---------------------------
    # Aggregates (always populated)
    # ---------------------------
    rec.update({
        "container_numbers": ",".join(container_numbers) if container_numbers else None,
        "container_count": str(len(container_numbers)) if container_numbers else None,
    })

    # ---------------------------
    # ONE record per shipment
    # ---------------------------
    container_records = [rec]

    # ---------------------------
    # DEBUG (must be BEFORE return)
    # ---------------------------
    if DEBUG:
        print("\n---- parse_shipment_obj DEBUG ----")
        print(f"Shipment: {shipment_id}")
        for i, r in enumerate(container_records, 1):
            print(f"\n--- Record #{i} ---")
            keys = [
                "JS_UniqueConsignRef", "JC_ContainerNum", "JC_SealNum", "RC_Code",
                "JL_Length", "JL_Height", "JL_Width",
                "JL_ActualWeight", "JL_ActualVolume",
                "container_count", "container_numbers",
                "JS_HouseBill", "JS_BookingReference",
                "consignee", "pickup_from", "deliver_to",
                "JS_RL_NKOrigin", "JS_RL_NKDestination",
                "steamshipLine", "carrier",
                "dep_date", "etaAtDestination", "arrival_date", "vessel"
            ]
            for k in keys:
                print(f"{k}: {r.get(k)}")
        print("---- end debug ----\n")

    return container_records


# ---------------------------
# DB helpers for bulk
# ---------------------------
def get_existing_shipments():
    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()
    existing = set()
    try:
        cursor.execute("SELECT JS_UniqueConsignRef FROM cargowise_containers_new")
        existing = {row[0] for row in cursor.fetchall() if row[0]}
    except Exception as e:
        print(f"❌ Error fetching existing shipments: {e}")
    finally:
        cursor.close()
        conn.close()
    return existing

def insert_container_records(container_records: List[Dict]):
    """
    Insert or update records in MySQL.
    Each record is uniquely identified by JS_UniqueConsignRef (shipment-level).
    If the container already exists for the shipment, update it; otherwise insert a new one.
    """
    if not container_records:
        return

    conn = mysql.connector.connect(**DB_CONFIG)
    cursor = conn.cursor()

    columns = list(container_records[0].keys())
    placeholders = ", ".join(["%s"] * len(columns))
    # update_fields = [f"{col} = %s" for col in columns if col not in ["JS_UniqueConsignRef", "JC_ContainerNum"]]
    update_fields = [
    f"{col} = %s"
    for col in columns
    if col != "JS_UniqueConsignRef"
]

    inserted_count = 0
    updated_count = 0

    try:
        for rec in container_records:
            shipment_id = rec.get("JS_UniqueConsignRef")
            # container_num = rec.get("JC_ContainerNum")

            # cursor.execute(
            #     """
            #     SELECT COUNT(*) 
            #     FROM cargowise_containers_new
            #     WHERE JS_UniqueConsignRef = %s AND (JC_ContainerNum = %s OR (%s IS NULL AND JC_ContainerNum IS NULL))
            #     """,
            #     (shipment_id, container_num, container_num)
            # )
            # exists = cursor.fetchone()[0] > 0
            cursor.execute(
                """
                SELECT COUNT(*)
                FROM cargowise_containers_new
                WHERE JS_UniqueConsignRef = %s
                """,
                (shipment_id,)
            )
            exists = cursor.fetchone()[0] > 0

            if exists:
                # update_sql = f"""
                #     UPDATE cargowise_containers_new
                #     SET {", ".join(update_fields)}
                #     WHERE JS_UniqueConsignRef = %s AND (JC_ContainerNum = %s OR (%s IS NULL AND JC_ContainerNum IS NULL))
                # """
                # values = [rec.get(c) for c in columns if c not in ["JS_UniqueConsignRef", "JC_ContainerNum"]]
                # cursor.execute(update_sql, values + [shipment_id, container_num, container_num])
                # updated_count += 1
                
                update_sql = f"""
                    UPDATE cargowise_containers_new
                    SET {", ".join(update_fields)}
                    WHERE JS_UniqueConsignRef = %s
                """
                values = [rec.get(c) for c in columns if c != "JS_UniqueConsignRef"]
                cursor.execute(update_sql, values + [shipment_id])
                updated_count += 1
                
                
            else:
                insert_sql = f"""
                    INSERT INTO cargowise_containers_new ({", ".join(columns)})
                    VALUES ({placeholders})
                """
                cursor.execute(insert_sql, [rec.get(c) for c in columns])
                inserted_count += 1

        conn.commit()
        # print(
        #     f"✅ Shipment_ID {container_records[0]['JS_UniqueConsignRef']}: "
        #     f"{inserted_count} inserted, {updated_count} updated (container-level tracking)"
        # )
        print(
            f"✅ Shipment_ID {container_records[0]['JS_UniqueConsignRef']}: "
            f"{inserted_count} inserted, {updated_count} updated (shipment-level tracking)"
        )

    except Exception as e:
        print(f"❌ DB operation error: {e}")
    finally:
        cursor.close()
        conn.close()

# ---------------------------
# Main
# ---------------------------
if __name__ == "__main__":
    if not API_URL_TEST:
        raise ValueError("API_URL_TEST is not set in .env")
    if not EXCEL_FILE or not os.path.isfile(EXCEL_FILE):
        raise FileNotFoundError(f"Excel file not found: {EXCEL_FILE}")

    df = pd.read_excel(EXCEL_FILE, dtype=str)
    existing_shipments = get_existing_shipments()
    print(f"📊 Found {len(existing_shipments)} existing shipments in DB")

    for _, row in df.iterrows():
        shipment_id = row.get("Shipment ID")
        if not shipment_id:
            print("⚠️ Missing shipment ID, skipping row")
            continue

        if shipment_id in existing_shipments:
            print(f"🔄 Shipment_ID {shipment_id} already exists — updating data from CargoWise instead of skipping.")

        print(f"\n📦 Processing Shipment_ID: {shipment_id}")
        xml_payload = build_shipment_xml(shipment_id)

        try:
            # response = requests.post(
            #     API_URL_TEST, headers=HEADERS, data=xml_payload, timeout=60, verify=False, 
            #     # auth=HTTPBasicAuth(USERNAME, PASSWORD)
            # )
            response = requests.post(
            API_URL_TEST,
            headers=HEADERS1,
            data=xml_payload,
            timeout=60,
            verify=False,
            auth=HTTPBasicAuth(USERNAME, PASSWORD)
        )
            response.raise_for_status()
        except Exception as err:
            print(f"❌ Error fetching Shipment_ID {shipment_id}: {err}")
            continue

        # Parse XML -> dict -> JSON-like dict
        try:
            dict_data = xmltodict.parse(response.text, process_namespaces=False)
            json_data = json.loads(json.dumps(dict_data))
        except Exception as e:
            print(f"❌ Error parsing XML for {shipment_id}: {e}")
            continue

        shipment = safe_dict(
            json_data.get("UniversalResponse", {})
            .get("Data", {})
            .get("UniversalShipment", {})
            .get("Shipment")
        )

        # ---- Fetch documents and attach them ----
        try:
            documents_json = fetch_documents_for_shipment(shipment_id)
        except Exception as e:
            print(f"⚠️ Documents fetch failed for {shipment_id}: {e}")
            documents_json = json.dumps([])

        # Parse and insert
        container_records = parse_shipment_obj(shipment_id, shipment, documents_json)
        insert_container_records(container_records)

    print("\n✅ All shipments processed successfully!")


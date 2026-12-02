#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
OIC XMLA COLLECTOR
Professional Terminal UI | Textual + Rich | Excel Only

INSTALL:
    python -m pip install -U curl_cffi textual rich

RUN TERMINAL UI:
    python oic_collector.py
    python oic_collector.py --cli

RUN HEADLESS:
    python oic_collector.py --test-only
    python oic_collector.py --headless
    python oic_collector.py --headless --codes AH FI

SHORTCUTS:
    Ctrl+R  Reload .env
    Ctrl+T  Test XMLA API
    Ctrl+D  Start collection
    Ctrl+S  Stop collection
    Ctrl+O  Open output directory
    Ctrl+Q  Quit

AUTHENTICATION:
    - Terminal UI opens before any network authentication.
    - JWT expiration is inspected locally and updated live.
    - Cookie validity is checked asynchronously using GenToken.
    - Editing Cookie triggers automatic revalidation.
    - Invalid/expired sessions never close the Terminal UI.
    - Successful GenToken requests update JWT and Cookie.
    - Authentication updates are saved to .env.
    - Session status is periodically revalidated.
    - No Selenium or automatic login is required.

ENVIRONMENT:
    OIC_BEARER_TOKEN=...
    OIC_COOKIE=...
    OIC_OUTPUT_DIR=output

OUTPUT:
    output/oic_insurance_YYYYMMDD_HHMMSS.xlsx

Single Python file.
No SQL Server.
No additional Python source files.
"""

from __future__ import annotations

import sys
from pathlib import Path

# Ensure local project modules take priority.
PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT))

import argparse
import base64
import hashlib
import json
import os
import re
import sys
import threading
import time
import zipfile
import uuid
import subprocess
import shutil

from oic_query import (PROFILES as QUERY_PROFILES, SCHEMA_VERSION, load_catalog, discover_fields,
                       validate_query, build_mdx as selected_mdx, query_hash,
                        cube_status, cube_profile, cube_options, CUBE_TYPES,
                        verify_field, catalog_verification_summary,
                        export_verified_catalogs, load_web_catalog)

from datetime import datetime, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from urllib.parse import urlparse
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape as xml_escape

from curl_cffi import requests
from curl_cffi.requests.exceptions import RequestException


# ============================================================
# CONFIGURATION
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
ENV_PATH = BASE_DIR / ".env"

BASE_URL = "https://onlinewebibs.oic.or.th"

PAGE_PATH = (
    "/WebForm/Dashboard/Pivot/"
    "DynamicPivotCube.aspx"
)

TOKEN_URL = (
    BASE_URL
    + "/WebForm/Dashboard/Pivot/"
    "PivotCube.asmx/GenToken"
)

XMLA_URL = (
    BASE_URL
    + "/xmla-proxy/api/xmla-proxy"
)

SOAP_NS = "http://schemas.xmlsoap.org/soap/envelope/"
XMLA_NS = "urn:schemas-microsoft-com:xml-analysis"
MD_NS = "urn:schemas-microsoft-com:xml-analysis:mddataset"

DEFAULT_TIMEOUT = 180
DEFAULT_RETRIES = 3

SESSION_RECHECK_SECONDS = 120
COOKIE_DEBOUNCE_SECONDS = 1.5

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/157.0.0.0 Safari/537.36"
)


# ============================================================
# INSURANCE PROFILES
# ============================================================

# Shared multi-cube profiles, including MR's unconfirmed YEAR.
PROFILES = {
    code: dict(name=p["name"], **{"class": p["cls"]}, catalog=p["catalog"],
               cube=p["cube"], column=p["year"] or "[VW PV MR AGGREGATE FY].[STATUS COMPANY PASS]",
               row1=p["row1"], row2=p["row2"], measures=p["measures"])
    for code, p in QUERY_PROFILES.items()
}


# ============================================================
# EXCEL COLUMNS
# ============================================================

EXCEL_COLUMNS = [
    "record_key",
    "insurance_code",
    "insurance_type",
    "catalog",
    "cube_name",
    "column_dimension",
    "column_member",
    "column_unique_name",
    "row_dimension_1",
    "row_member_1",
    "row_unique_name_1",
    "row_dimension_2",
    "row_member_2",
    "row_unique_name_2",
    "aggregation_level",
    "measure",
    "metric_value",
    "metric_raw",
    "last_data_update",
    "retrieved_at",
]


# ============================================================
# ENVIRONMENT MANAGER
# ============================================================

ENV_LOCK = threading.RLock()


def normalize_token(value: str) -> str:
    value = (value or "").strip()

    if value.lower().startswith("bearer "):
        value = value[7:].strip()

    if value.startswith("REPLACE_WITH"):
        return ""

    return value


def normalize_cookie(value: str) -> str:
    value = (value or "").strip()

    if value.lower().startswith("cookie:"):
        value = value[7:].strip()

    if value.startswith("OIC_COOKIE="):
        value = value[len("OIC_COOKIE="):].strip()

    if (
        len(value) >= 2
        and value[0] == value[-1]
        and value[0] in ('"', "'")
    ):
        value = value[1:-1]

    return value


def read_env() -> dict[str, str]:
    with ENV_LOCK:
        if not ENV_PATH.exists():
            return {}

        result = {}

        content = ENV_PATH.read_text(
            encoding="utf-8-sig"
        )

        for raw_line in content.splitlines():
            line = raw_line.strip()

            if not line or line.startswith("#"):
                continue

            if "=" not in line:
                continue

            key, value = line.split("=", 1)

            key = key.strip()
            value = value.strip()

            if not re.fullmatch(
                r"[A-Za-z_][A-Za-z0-9_]*",
                key,
            ):
                continue

            if (
                len(value) >= 2
                and value[0] == value[-1]
                and value[0] in ('"', "'")
            ):
                value = value[1:-1]

            result[key] = value

        return result


def update_env(updates: dict[str, str]) -> None:
    """
    Update selected keys while preserving unrelated
    configuration such as USER and PASSWORD.
    """

    with ENV_LOCK:
        if ENV_PATH.exists():
            original = ENV_PATH.read_text(
                encoding="utf-8-sig"
            )
        else:
            original = ""

        lines = original.splitlines()
        output_lines = []
        completed = set()

        for line in lines:
            match = re.match(
                r"^(\s*)([A-Za-z_][A-Za-z0-9_]*)(\s*=)",
                line,
            )

            if not match:
                output_lines.append(line)
                continue

            key = match.group(2)

            if key not in updates:
                output_lines.append(line)
                continue

            if key in completed:
                continue

            value = str(updates[key])

            value = value.replace(
                "\r", ""
            ).replace(
                "\n", ""
            )

            if value != value.strip():
                value = json.dumps(
                    value,
                    ensure_ascii=False,
                )

            output_lines.append(
                f"{match.group(1)}"
                f"{key}"
                f"{match.group(3)}"
                f"{value}"
            )

            completed.add(key)

        for key, raw_value in updates.items():
            if key in completed:
                continue

            value = str(raw_value).replace(
                "\r", ""
            ).replace(
                "\n", ""
            )

            output_lines.append(
                f"{key}={value}"
            )

        temporary = ENV_PATH.with_name(
            ".env.oic.tmp"
        )

        try:
            temporary.write_text(
                "\n".join(output_lines).rstrip("\n")
                + "\n",
                encoding="utf-8",
            )

            os.replace(
                temporary,
                ENV_PATH,
            )

        finally:
            temporary.unlink(
                missing_ok=True
            )


def env_signature():
    try:
        stat = ENV_PATH.stat()
        return (
            stat.st_mtime_ns,
            stat.st_size,
        )

    except OSError:
        return None


def resolve_output_path(raw: str) -> Path:
    raw = (raw or "").strip() or "output"

    path = Path(raw).expanduser()

    if not path.is_absolute():
        path = BASE_DIR / path

    return path.resolve()


# ============================================================
# JWT INSPECTOR
# ============================================================

def decode_jwt_payload(token: str) -> dict:
    token = normalize_token(token)

    try:
        parts = token.split(".")

        if len(parts) != 3:
            return {}

        encoded = parts[1]

        encoded += "=" * (
            -len(encoded) % 4
        )

        decoded = base64.urlsafe_b64decode(
            encoded.encode("ascii")
        )

        payload = json.loads(
            decoded.decode("utf-8")
        )

        return (
            payload
            if isinstance(payload, dict)
            else {}
        )

    except Exception:
        return {}


def format_remaining(seconds: int) -> str:
    if seconds <= 0:
        return "00:00:00"

    hours, remainder = divmod(
        seconds,
        3600,
    )

    minutes, seconds = divmod(
        remainder,
        60,
    )

    return (
        f"{hours:02}:"
        f"{minutes:02}:"
        f"{seconds:02}"
    )


def jwt_info(token: str) -> dict:
    token = normalize_token(token)

    result = {
        "status": "MISSING",
        "issued": "—",
        "expires": "—",
        "lifetime": "—",
        "remaining": "—",
        "remaining_seconds": 0,
        "exp": 0,
    }

    if not token:
        return result

    payload = decode_jwt_payload(token)

    try:
        iat = int(payload["iat"])
        exp = int(payload["exp"])

        issued = datetime.fromtimestamp(
            iat
        ).strftime(
            "%Y-%m-%d %H:%M:%S"
        )

        expires = datetime.fromtimestamp(
            exp
        ).strftime(
            "%Y-%m-%d %H:%M:%S"
        )

    except (
        KeyError,
        TypeError,
        ValueError,
        OverflowError,
        OSError,
    ):
        result["status"] = "INVALID"
        return result

    now = int(time.time())

    remaining = max(
        0,
        exp - now,
    )

    lifetime = (
        exp - iat
    ) / 60

    result.update({
        "status": (
            "VALID"
            if exp > now
            else "EXPIRED"
        ),
        "issued": issued,
        "expires": expires,
        "lifetime": f"{lifetime:g} min",
        "remaining": format_remaining(
            remaining
        ),
        "remaining_seconds": remaining,
        "exp": exp,
    })

    return result


def jwt_is_valid_time(
    token: str,
    margin_seconds: int = 120,
) -> bool:
    details = jwt_info(token)

    return (
        details["status"] == "VALID"
        and details["remaining_seconds"] > margin_seconds
    )


# ============================================================
# MDX QUERY BUILDER
# ============================================================

def build_mdx(profile: dict) -> str:
    measures = ",".join(
        f"[Measures].[{name}]"
        for name in profile["measures"]
    )

    column = profile["column"]
    row1 = profile["row1"]
    row2 = profile["row2"]

    dx_columns = (
        f"NonEmpty({{{column}.allMembers}}, "
        f"{{{measures}}})"
    )

    if row2:
        subtotal = (
            "NonEmpty("
            f"CrossJoin({{{row1}.allMembers}},"
            f"{{({row2}.[All])}}), "
            f"{{{measures}}})"
        )

        details = (
            "NonEmpty("
            f"CrossJoin({{{row1}.allMembers}},"
            f"{{{row2}.allMembers}}), "
            f"{{{measures}}})"
        )

        dx_rows = (
            f"Union({subtotal},{details})"
        )

    else:
        dx_rows = (
            f"NonEmpty({{{row1}.allMembers}}, "
            f"{{{measures}}})"
        )

    return (
        f"with set [DX_columns] as {dx_columns} "
        f"set [DX_rows] as {dx_rows} "
        f"SELECT CrossJoin([DX_columns],{{{measures}}}) "
        "DIMENSION PROPERTIES "
        "PARENT_UNIQUE_NAME,"
        "HIERARCHY_UNIQUE_NAME,"
        "MEMBER_VALUE ON columns,"
        "[DX_rows] DIMENSION PROPERTIES "
        "PARENT_UNIQUE_NAME,"
        "HIERARCHY_UNIQUE_NAME,"
        "MEMBER_VALUE ON rows "
        f"FROM [{profile['cube']}] "
        "CELL PROPERTIES "
        "VALUE, FORMAT_STRING, LANGUAGE, "
        "BACK_COLOR, FORE_COLOR, FONT_FLAGS"
    )


# ============================================================
# SOAP XMLA BUILDER
# ============================================================

def build_soap(profile: dict) -> bytes:
    envelope = ET.Element(
        f"{{{SOAP_NS}}}Envelope"
    )

    body = ET.SubElement(
        envelope,
        f"{{{SOAP_NS}}}Body",
    )

    execute = ET.SubElement(
        body,
        f"{{{XMLA_NS}}}Execute",
    )

    command = ET.SubElement(
        execute,
        f"{{{XMLA_NS}}}Command",
    )

    ET.SubElement(
        command,
        f"{{{XMLA_NS}}}Statement",
    ).text = build_mdx(profile)

    properties = ET.SubElement(
        execute,
        f"{{{XMLA_NS}}}Properties",
    )

    property_list = ET.SubElement(
        properties,
        f"{{{XMLA_NS}}}PropertyList",
    )

    values = {
        "Catalog": profile["catalog"],
        "ShowHiddenCubes": "True",
        "SspropInitAppName": (
            "Microsoft SQL Server Management Studio"
        ),
        "Timeout": "3600",
        "LocaleIdentifier": "9",
    }

    for key, value in values.items():
        ET.SubElement(
            property_list,
            f"{{{XMLA_NS}}}{key}",
        ).text = value

    return ET.tostring(
        envelope,
        encoding="utf-8",
        xml_declaration=False,
    )


# ============================================================
# XML UTILITIES
# ============================================================

def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def child_text(
    element: ET.Element,
    name: str,
) -> str:
    for child in element:
        if local_name(child.tag) == name:
            return child.text or ""

    return ""


def parse_xmla_response(
    content: bytes,
    code: str,
) -> ET.Element:
    try:
        root = ET.fromstring(content)

    except ET.ParseError as exc:
        raise RuntimeError(
            f"{code}: Invalid XML response: {exc}"
        ) from exc

    for element in root.iter():
        if local_name(element.tag) == "Fault":
            message = " ".join(
                (node.text or "").strip()
                for node in element.iter()
                if node.text
            )

            raise RuntimeError(
                f"{code}: SOAP Fault: {message[:400]}"
            )

    mdroot = next(
        (
            element
            for element in root.iter()
            if element.tag == f"{{{MD_NS}}}root"
        ),
        None,
    )

    if mdroot is None:
        raise RuntimeError(
            f"{code}: XMLA multidimensional dataset not found"
        )

    return mdroot


# ============================================================
# AUTHENTICATION ERRORS
# ============================================================

class OICAuthenticationError(RuntimeError):
    pass


class OICSessionExpired(OICAuthenticationError):
    pass


class OICStopped(RuntimeError):
    pass


# ============================================================
# OIC HTTP CLIENT
# ============================================================

class OICClient:
    def __init__(
        self,
        cookie: str = "",
        token: str = "",
        timeout: int = DEFAULT_TIMEOUT,
        retries: int = DEFAULT_RETRIES,
        on_auth=None,
        on_log=None,
        stop_event=None,
    ):
        self.session = requests.Session()

        self.session.headers.update({
            "User-Agent": USER_AGENT,
            "Accept-Language": "th-TH,th;q=0.9",
        })

        self.timeout = timeout
        self.retries = max(2, retries)

        self.token = normalize_token(token)

        self.on_auth = on_auth
        self.on_log = on_log

        self.stop_event = (
            stop_event
            if stop_event is not None
            else threading.Event()
        )

        self.load_cookie(
            normalize_cookie(cookie)
        )

    def load_cookie(self, raw: str) -> None:
        hostname = urlparse(
            BASE_URL
        ).hostname

        for part in raw.split(";"):
            name, separator, value = (
                part.strip().partition("=")
            )

            if not separator or not name:
                continue

            self.session.cookies.set(
                name.strip(),
                value.strip(),
                domain=hostname,
                path="/",
                secure=True,
            )

    def cookie_header(self) -> str:
        hostname = urlparse(
            BASE_URL
        ).hostname

        values = {}

        for cookie in self.session.cookies.jar:
            domain = cookie.domain.lstrip(".")

            if domain == hostname:
                values[cookie.name] = cookie.value

        return "; ".join(
            f"{key}={value}"
            for key, value in values.items()
        )

    def page_path(self, code: str) -> str:
        profile = PROFILES[code]

        return (
            f"{PAGE_PATH}"
            f"?Class={profile['class']}"
        )

    def check_stop(self) -> None:
        if self.stop_event.is_set():
            raise OICStopped(
                "Collection stopped by user"
            )

    def log(
        self,
        message: str,
        level: str = "info",
    ) -> None:
        if self.on_log:
            self.on_log(
                message,
                level,
            )

    def gen_headers(self, code: str) -> dict:
        return {
            "Accept": (
                "application/json, text/javascript, "
                "*/*; q=0.01"
            ),
            "Content-Type": (
                "application/json; charset=UTF-8"
            ),
            "Origin": BASE_URL,
            "Referer": (
                BASE_URL + self.page_path(code)
            ),
            "X-Requested-With": "XMLHttpRequest",
        }

    def request_token(self, code: str) -> str:
        self.check_stop()

        self.log(
            f"GenToken / requesting JWT for {code}"
        )

        payload = {
            "_tk": "Init",
            "_pageUrl": self.page_path(code),
        }

        try:
            response = self.session.post(
                TOKEN_URL,
                json=payload,
                headers=self.gen_headers(code),
                timeout=(15, 45),
                allow_redirects=False,
            )

        except RequestException as exc:
            raise OICAuthenticationError(
                "GenToken network error: "
                f"{type(exc).__name__}: {exc}"
            ) from exc

        if response.status_code in (
            301,
            302,
            303,
            307,
            308,
        ):
            raise OICSessionExpired(
                "SESSION_EXPIRED / redirected to login"
            )

        if response.status_code in (401, 403):
            raise OICAuthenticationError(
                f"GenToken HTTP {response.status_code} "
                "/ authorization rejected"
            )

        if response.status_code != 200:
            raise OICAuthenticationError(
                f"GenToken HTTP {response.status_code}"
            )

        try:
            data = response.json()

        except ValueError as exc:
            raise OICAuthenticationError(
                "GenToken returned non-JSON content"
            ) from exc

        token = (
            data.get("d")
            if isinstance(data, dict)
            else None
        )

        if not isinstance(token, str):
            raise OICAuthenticationError(
                "GenToken response has no JWT field 'd'"
            )

        token = normalize_token(token)

        if token == "SESSION_EXPIRED":
            raise OICSessionExpired(
                "SESSION_EXPIRED"
            )

        if len(token.split(".")) != 3:
            status = (
                token
                if re.fullmatch(
                    r"[A-Z_]{3,80}",
                    token,
                )
                else "UNEXPECTED_RESPONSE"
            )

            raise OICAuthenticationError(
                f"GenToken: {status}"
            )

        information = jwt_info(token)

        if information["status"] != "VALID":
            raise OICAuthenticationError(
                "GenToken returned invalid/expired JWT"
            )

        self.token = token

        current_cookie = self.cookie_header()

        if self.on_auth:
            self.on_auth(
                token,
                current_cookie,
            )

        self.log(
            "GenToken SUCCESS / "
            f"expires {information['expires']}",
            "success",
        )

        return token

    def ensure_token(
        self,
        code: str,
        force: bool = False,
    ) -> str:
        if (
            not force
            and jwt_is_valid_time(
                self.token,
                margin_seconds=120,
            )
        ):
            return self.token

        return self.request_token(code)

    def fetch(
        self,
        code: str,
    ) -> tuple[ET.Element, int]:
        self.check_stop()

        self.ensure_token(code)

        payload = build_soap(
            PROFILES[code]
        )

        for attempt in range(
            1,
            self.retries + 1,
        ):
            self.check_stop()

            headers = {
                "Accept": "text/plain, */*; q=0.01",
                "Content-Type": "text/xml",
                "Origin": BASE_URL,
                "Referer": (
                    BASE_URL + self.page_path(code)
                ),
                "X-Requested-With": "XMLHttpRequest",
                "Authorization": (
                    f"Bearer {self.token}"
                ),
            }

            try:
                response = self.session.post(
                    XMLA_URL,
                    data=payload,
                    headers=headers,
                    timeout=(15, self.timeout),
                    allow_redirects=False,
                )

            except RequestException as exc:
                if attempt >= self.retries:
                    raise RuntimeError(
                        f"{code}: Network error: {exc}"
                    ) from exc

                delay = min(
                    2 ** attempt,
                    15,
                )

                self.log(
                    f"{code}: network retry "
                    f"{attempt}/{self.retries}",
                    "warning",
                )

                if self.stop_event.wait(delay):
                    self.check_stop()

                continue

            status = response.status_code

            if status == 200:
                return (
                    parse_xmla_response(
                        response.content,
                        code,
                    ),
                    len(response.content),
                )

            if status in (401, 403):
                if attempt == 1:
                    self.log(
                        f"{code}: HTTP {status} / "
                        "refreshing JWT",
                        "warning",
                    )

                    self.ensure_token(
                        code,
                        force=True,
                    )

                    continue

                raise OICAuthenticationError(
                    f"{code}: HTTP {status} "
                    "after JWT refresh"
                )

            if 300 <= status < 400:
                raise OICSessionExpired(
                    f"{code}: HTTP {status} / login redirect"
                )

            if (
                status in (
                    429,
                    500,
                    502,
                    503,
                    504,
                )
                and attempt < self.retries
            ):
                retry_after = response.headers.get(
                    "Retry-After",
                    "",
                )

                if retry_after.isdigit():
                    delay = min(
                        int(retry_after),
                        60,
                    )
                else:
                    delay = min(
                        2 ** attempt,
                        15,
                    )

                self.log(
                    f"{code}: HTTP {status} / "
                    f"retry in {delay}s",
                    "warning",
                )

                if self.stop_event.wait(delay):
                    self.check_stop()

                continue

            raise RuntimeError(
                f"{code}: XMLA HTTP {status}"
            )

        raise RuntimeError(
            f"{code}: XMLA request failed"
        )

    def close(self) -> None:
        self.session.close()


# ============================================================
# XMLA DATA EXTRACTION
# ============================================================

def members_from_tuple(
    element: ET.Element,
) -> list[dict]:
    result = []

    for member in element.findall(
        f"{{{MD_NS}}}Member"
    ):
        unique_name = child_text(
            member,
            "UName",
        )

        result.append({
            "dimension": member.attrib.get(
                "Hierarchy",
                "",
            ),
            "caption": child_text(
                member,
                "Caption",
            ),
            "unique_name": unique_name,
            "is_all": unique_name.endswith(
                "[All]"
            ),
        })

    return result


def empty_member() -> dict:
    return {
        "dimension": "",
        "caption": "",
        "unique_name": "",
        "is_all": False,
    }


def parse_dataset(
    mdroot: ET.Element,
    code: str,
) -> list[dict]:
    profile = PROFILES[code]

    axes_element = mdroot.find(
        f"{{{MD_NS}}}Axes"
    )

    if axes_element is None:
        raise RuntimeError(
            f"{code}: XMLA response has no Axes"
        )

    axes = {
        axis.attrib.get("name"): axis
        for axis in axes_element.findall(
            f"{{{MD_NS}}}Axis"
        )
    }

    axis0_element = axes.get("Axis0")
    axis1_element = axes.get("Axis1")

    if (
        axis0_element is None
        or axis1_element is None
    ):
        raise RuntimeError(
            f"{code}: Missing Axis0 or Axis1"
        )

    axis0 = [
        members_from_tuple(element)
        for element in axis0_element.findall(
            f".//{{{MD_NS}}}Tuples/"
            f"{{{MD_NS}}}Tuple"
        )
    ]

    axis1 = [
        members_from_tuple(element)
        for element in axis1_element.findall(
            f".//{{{MD_NS}}}Tuples/"
            f"{{{MD_NS}}}Tuple"
        )
    ]

    if not axis0:
        raise RuntimeError(
            f"{code}: Axis0 has no tuples"
        )

    cube_name = profile["cube"]
    last_data_update = ""

    for element in mdroot.iter():
        name = local_name(
            element.tag
        )

        if name == "CubeName" and element.text:
            cube_name = element.text

        elif (
            name == "LastDataUpdate"
            and element.text
        ):
            last_data_update = element.text

    cells_element = mdroot.find(
        f"{{{MD_NS}}}CellData"
    )

    if cells_element is None:
        raise RuntimeError(
            f"{code}: XMLA response has no CellData"
        )

    results = []
    column_count = len(axis0)

    retrieved_at = datetime.now(
        timezone.utc
    ).strftime(
        "%Y-%m-%dT%H:%M:%SZ"
    )

    for cell in cells_element.findall(
        f"{{{MD_NS}}}Cell"
    ):
        raw_value = cell.findtext(
            f"{{{MD_NS}}}Value"
        )

        if (
            raw_value is None
            or raw_value.strip() == ""
        ):
            continue

        ordinal = int(
            cell.attrib["CellOrdinal"]
        )

        row_index, column_index = divmod(
            ordinal,
            column_count,
        )

        if row_index >= len(axis1):
            raise RuntimeError(
                f"{code}: Invalid CellOrdinal {ordinal}"
            )

        column_members = axis0[
            column_index
        ]

        row_members = axis1[
            row_index
        ]

        measure = next(
            (
                member
                for member in column_members
                if member["dimension"] == "[Measures]"
            ),
            None,
        )

        dimension_members = [
            member
            for member in column_members
            if member["dimension"] != "[Measures]"
        ]

        column_member = (
            dimension_members[0]
            if dimension_members
            else empty_member()
        )

        row_member_1 = (
            row_members[0]
            if len(row_members) > 0
            else empty_member()
        )

        row_member_2 = (
            row_members[1]
            if len(row_members) > 1
            else empty_member()
        )

        if row_members and all(
            member["is_all"]
            for member in row_members
        ):
            aggregation_level = "TOTAL"

        elif any(
            member["is_all"]
            for member in row_members
        ):
            aggregation_level = "SUBTOTAL"

        else:
            aggregation_level = "DETAIL"

        key_source = json.dumps(
            [
                profile["catalog"],
                cube_name,
                [
                    member["unique_name"]
                    for member in column_members
                ],
                [
                    member["unique_name"]
                    for member in row_members
                ],
            ],
            ensure_ascii=False,
            separators=(",", ":"),
        )

        record_key = hashlib.sha256(
            key_source.encode("utf-8")
        ).hexdigest()

        results.append({
            "record_key": record_key,
            "insurance_code": code,
            "insurance_type": profile["name"],
            "catalog": profile["catalog"],
            "cube_name": cube_name,
            "column_dimension": (
                column_member["dimension"]
            ),
            "column_member": (
                column_member["caption"]
            ),
            "column_unique_name": (
                column_member["unique_name"]
            ),
            "row_dimension_1": (
                row_member_1["dimension"]
            ),
            "row_member_1": (
                row_member_1["caption"]
            ),
            "row_unique_name_1": (
                row_member_1["unique_name"]
            ),
            "row_dimension_2": (
                row_member_2["dimension"]
            ),
            "row_member_2": (
                row_member_2["caption"]
            ),
            "row_unique_name_2": (
                row_member_2["unique_name"]
            ),
            "aggregation_level": aggregation_level,
            "measure": (
                measure["caption"]
                if measure
                else ""
            ),
            "metric_value": raw_value,
            "metric_raw": raw_value,
            "last_data_update": last_data_update,
            "retrieved_at": retrieved_at,
        })

    if not results:
        raise RuntimeError(
            f"{code}: No nonempty data cells returned"
        )

    return results


# ============================================================
# XLSX WRITER
# ============================================================

def excel_column_letter(number: int) -> str:
    result = ""

    while number:
        number, remainder = divmod(
            number - 1,
            26,
        )

        result = (
            chr(65 + remainder)
            + result
        )

    return result


def excel_number(value):
    try:
        number = Decimal(
            str(value)
        )

        if not number.is_finite():
            return None

        significant_digits = len(
            number.normalize().as_tuple().digits
        )

        if significant_digits > 15:
            return None

        return number

    except (
        InvalidOperation,
        ValueError,
        TypeError,
    ):
        return None


def excel_cell(
    address: str,
    value,
    header: bool = False,
    numeric: bool = False,
) -> str:
    style = (
        ' s="1"'
        if header
        else ""
    )

    if numeric:
        number = excel_number(value)

        if number is not None:
            return (
                f'<c r="{address}"{style}>'
                f"<v>{number}</v>"
                "</c>"
            )

    text = xml_escape(
        str(
            value
            if value is not None
            else ""
        )
    )

    return (
        f'<c r="{address}"{style} t="inlineStr">'
        f'<is><t xml:space="preserve">{text}</t></is>'
        "</c>"
    )


def write_sheet(
    archive: zipfile.ZipFile,
    sheet_index: int,
    records: list[dict],
    stop_event=None,
) -> None:
    sheet_path = (
        f"xl/worksheets/sheet{sheet_index}.xml"
    )

    with archive.open(
        sheet_path,
        "w",
        force_zip64=True,
    ) as stream:

        def write_xml(value: str) -> None:
            stream.write(
                value.encode("utf-8")
            )

        write_xml(
            '<?xml version="1.0" encoding="UTF-8" '
            'standalone="yes"?>'
            '<worksheet xmlns="http://schemas.'
            'openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView workbookViewId="0" '
            'showGridLines="0"/></sheetViews>'
            '<sheetFormatPr defaultRowHeight="15"/>'
            "<sheetData>"
        )

        header_cells = "".join(
            excel_cell(
                f"{excel_column_letter(index)}1",
                column,
                header=True,
            )
            for index, column in enumerate(
                EXCEL_COLUMNS,
                1,
            )
        )

        write_xml(
            f'<row r="1">{header_cells}</row>'
        )

        for row_number, record in enumerate(
            records,
            2,
        ):
            if (
                stop_event is not None
                and row_number % 100 == 0
                and stop_event.is_set()
            ):
                raise OICStopped(
                    "Excel export stopped"
                )

            cells = []

            for col_number, column in enumerate(
                EXCEL_COLUMNS,
                1,
            ):
                address = (
                    f"{excel_column_letter(col_number)}"
                    f"{row_number}"
                )

                cells.append(
                    excel_cell(
                        address,
                        record.get(
                            column,
                            "",
                        ),
                        numeric=(
                            column == "metric_value"
                        ),
                    )
                )

            write_xml(
                f'<row r="{row_number}">'
                f'{"".join(cells)}'
                "</row>"
            )

        last_row = len(records) + 1

        write_xml(
            "</sheetData>"
            f'<autoFilter ref="A1:T{last_row}"/>'
            "</worksheet>"
        )


def export_excel(
    data_by_code: dict[str, list[dict]],
    output_dir: Path,
    on_log=None,
    stop_event=None,
) -> Path:
    if not data_by_code:
        raise RuntimeError(
            "No data available for Excel export"
        )

    output_dir.mkdir(
        parents=True,
        exist_ok=True,
    )

    filename = (
        "oic_insurance_"
        + datetime.now().strftime(
            "%Y%m%d_%H%M%S"
        )
        + ".xlsx"
    )

    output_path = output_dir / filename

    sheets = list(
        data_by_code.items()
    )

    content_types = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<Types xmlns="http://schemas.openxmlformats.org/'
        'package/2006/content-types">',
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.'
        'relationships+xml"/>',
        '<Default Extension="xml" '
        'ContentType="application/xml"/>',
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.'
        'spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.'
        'spreadsheetml.styles+xml"/>',
    ]

    for index in range(
        1,
        len(sheets) + 1,
    ):
        content_types.append(
            f'<Override PartName="/xl/worksheets/'
            f'sheet{index}.xml" '
            'ContentType="application/vnd.openxmlformats-'
            'officedocument.spreadsheetml.worksheet+xml"/>'
        )

    content_types.append(
        "</Types>"
    )

    workbook_sheets = "".join(
        f'<sheet name="{xml_escape(code)}" '
        f'sheetId="{index}" r:id="rId{index}"/>'
        for index, (code, _) in enumerate(
            sheets,
            1,
        )
    )

    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<workbook xmlns="http://schemas.openxmlformats.'
        'org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships">'
        f"<sheets>{workbook_sheets}</sheets>"
        "</workbook>"
    )

    workbook_relationships = [
        '<?xml version="1.0" encoding="UTF-8"?>',
        '<Relationships xmlns="http://schemas.'
        'openxmlformats.org/package/2006/relationships">',
    ]

    for index in range(
        1,
        len(sheets) + 1,
    ):
        workbook_relationships.append(
            f'<Relationship Id="rId{index}" '
            'Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/worksheet" '
            f'Target="worksheets/sheet{index}.xml"/>'
        )

    workbook_relationships.append(
        '<Relationship Id="rIdStyles" '
        'Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )

    workbook_relationships.append(
        "</Relationships>"
    )

    root_relationships = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.'
        'org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/'
        'officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.'
        'org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Calibri"/></font>'
        '<font><b/><sz val="11"/>'
        '<color rgb="FFFFFFFF"/>'
        '<name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="2">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="solid">'
        '<fgColor rgb="FF17324D"/>'
        "</patternFill></fill>"
        "</fills>"
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1">'
        '<xf numFmtId="0" fontId="0" fillId="0" '
        'borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" '
        'borderId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="1" '
        'borderId="0" applyFont="1" applyFill="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    try:
        with zipfile.ZipFile(
            output_path,
            "w",
            compression=zipfile.ZIP_DEFLATED,
            compresslevel=6,
        ) as archive:

            archive.writestr(
                "[Content_Types].xml",
                "".join(content_types),
            )

            archive.writestr(
                "_rels/.rels",
                root_relationships,
            )

            archive.writestr(
                "xl/workbook.xml",
                workbook_xml,
            )

            archive.writestr(
                "xl/_rels/workbook.xml.rels",
                "".join(workbook_relationships),
            )

            archive.writestr(
                "xl/styles.xml",
                styles_xml,
            )

            for index, (
                code,
                records,
            ) in enumerate(
                sheets,
                1,
            ):
                if (
                    stop_event is not None
                    and stop_event.is_set()
                ):
                    raise OICStopped(
                        "Excel export stopped"
                    )

                if on_log:
                    on_log(
                        f"Writing Excel {code}: "
                        f"{len(records):,} rows",
                        "info",
                    )

                write_sheet(
                    archive,
                    index,
                    records,
                    stop_event=stop_event,
                )

        return output_path

    except Exception:
        output_path.unlink(
            missing_ok=True
        )
        raise


# ============================================================
# COLLECTION ENGINE
# ============================================================

def collect(
    codes: list[str],
    cookie: str,
    token: str,
    output_dir: Path,
    timeout: int = DEFAULT_TIMEOUT,
    retries: int = DEFAULT_RETRIES,
    test_only: bool = False,
    stop_event=None,
    on_log=None,
    on_auth=None,
    on_result=None,
    on_progress=None,
) -> dict:
    """
    Run the original XMLA data extraction workflow.

    Session and authentication failures are raised to
    the caller. The Terminal UI handles them without
    closing the application.
    """

    client = OICClient(
        cookie=cookie,
        token=token,
        timeout=timeout,
        retries=retries,
        on_auth=on_auth,
        on_log=on_log,
        stop_event=stop_event,
    )

    data_by_code = {}
    failed_codes = {}

    selected_codes = (
        codes[:1]
        if test_only
        else codes
    )

    try:
        first_code = selected_codes[0]

        client.request_token(
            first_code
        )

        for index, code in enumerate(
            selected_codes,
            1,
        ):
            client.check_stop()

            if on_result:
                on_result(
                    code,
                    "RUNNING",
                    0,
                    0,
                )

            if on_log:
                on_log(
                    f"{code}: requesting XMLA cube",
                    "info",
                )

            try:
                mdroot, response_size = client.fetch(
                    code
                )

                records = parse_dataset(
                    mdroot,
                    code,
                )

                data_by_code[code] = records

                if on_result:
                    on_result(
                        code,
                        "SUCCESS",
                        len(records),
                        response_size,
                    )

                if on_log:
                    on_log(
                        f"{code}: "
                        f"{len(records):,} rows / "
                        f"{response_size:,} bytes",
                        "success",
                    )

            except OICStopped:
                raise

            except OICAuthenticationError:
                raise

            except Exception as exc:
                failed_codes[code] = str(exc)

                if on_result:
                    on_result(
                        code,
                        "FAILED",
                        0,
                        0,
                    )

                if on_log:
                    on_log(
                        f"{code}: {exc}",
                        "error",
                    )

                if test_only:
                    raise

            if on_progress:
                on_progress(
                    index,
                    len(selected_codes),
                )

        total_rows = sum(
            len(records)
            for records in data_by_code.values()
        )

        if test_only:
            return {
                "rows": total_rows,
                "errors": failed_codes,
                "output": None,
                "completed": list(
                    data_by_code
                ),
            }

        client.check_stop()

        if not data_by_code:
            raise RuntimeError(
                "No successful XMLA datasets to export"
            )

        if on_log:
            on_log(
                "Creating Excel workbook...",
                "info",
            )

        output_path = export_excel(
            data_by_code,
            output_dir,
            on_log=on_log,
            stop_event=stop_event,
        )

        return {
            "rows": total_rows,
            "errors": failed_codes,
            "output": output_path,
            "completed": list(
                data_by_code
            ),
        }

    finally:
        client.close()


# ============================================================
# HEADLESS MODE
# ============================================================

def run_headless(args) -> int:
    config = read_env()

    cookie = normalize_cookie(
        config.get(
            "OIC_COOKIE",
            "",
        )
    )

    token = normalize_token(
        config.get(
            "OIC_BEARER_TOKEN",
            "",
        )
    )

    if not cookie:
        print(
            "ERROR: OIC_COOKIE is missing",
            file=sys.stderr,
        )
        return 1

    output_dir = resolve_output_path(
        config.get(
            "OIC_OUTPUT_DIR",
            "output",
        )
    )

    def logger(
        message: str,
        level: str = "info",
    ) -> None:
        now = datetime.now().strftime(
            "%H:%M:%S"
        )

        print(
            f"[{now}] [{level.upper()}] {message}",
            flush=True,
        )

    def auth_updated(
        new_token: str,
        new_cookie: str,
    ) -> None:
        update_env({
            "OIC_BEARER_TOKEN": new_token,
            "OIC_COOKIE": new_cookie,
        })

    try:
        result = collect(
            codes=args.codes,
            cookie=cookie,
            token=token,
            output_dir=output_dir,
            timeout=args.timeout,
            retries=args.retries,
            test_only=args.test_only,
            on_log=logger,
            on_auth=auth_updated,
        )

        logger(
            f"Completed: {result['rows']:,} rows",
            "success",
        )

        if result["output"]:
            logger(
                f"Excel: {result['output']}",
                "success",
            )

        return (
            2
            if result["errors"]
            else 0
        )

    except KeyboardInterrupt:
        logger(
            "Interrupted",
            "warning",
        )
        return 130

    except Exception as exc:
        logger(
            str(exc),
            "error",
        )
        return 1



# ============================================================
# APPLIED QUERY STORAGE — CANONICAL + LEGACY COMPATIBILITY
# ============================================================
# Historical local branches stored each entry in "config" and optionally
# "plan". This branch stores "query" and "task_plan". Both are accepted,
# but only the canonical format is written after backing up the original.

from contextlib import contextmanager

APPLIED_STORAGE_VERSION = 2


@contextmanager
def applied_list_write_lock(path: Path):
    """Serialize Main App and Designer read/modify/write transactions."""
    path.parent.mkdir(parents=True, exist_ok=True)
    lock_path = path.with_name(path.name + ".write.lock")
    with lock_path.open("a+b") as handle:
        handle.seek(0, os.SEEK_END)
        if handle.tell() == 0:
            handle.write(b"\0")
            handle.flush()
        acquired = False
        start = time.monotonic()
        try:
            while not acquired:
                try:
                    handle.seek(0)
                    if os.name == "nt":
                        import msvcrt
                        msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
                    else:
                        import fcntl
                        fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
                    acquired = True
                except (OSError, BlockingIOError):
                    if time.monotonic() - start >= 10:
                        raise TimeoutError("Applied Query List is busy; retry APPLY")
                    time.sleep(0.08)
            yield
        finally:
            if acquired:
                handle.seek(0)
                if os.name == "nt":
                    import msvcrt
                    msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
                else:
                    import fcntl
                    fcntl.flock(handle.fileno(), fcntl.LOCK_UN)


def _applied_query_number(value) -> int | None:
    if not isinstance(value, str) or not re.fullmatch(r"Q[0-9]{3,}", value):
        return None
    return int(value[1:])


def applied_query_identity(config: dict) -> str:
    """Order-sensitive fingerprint; ignores worker count and run history."""
    values = {
        key: config.get(key, [] if key in ("x", "y", "measures", "filters") else None)
        for key in ("code", "cube", "x", "y", "measures", "filters")
    }
    return json.dumps(values, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def read_applied_queries(path: Path) -> tuple[dict, bool]:
    """Read old 'config'/'plan' and current 'query'/'task_plan' schemas.

    Never modify the file during reading. An invalid legacy record is
    reported with its index rather than discarded or silently overwritten.
    """
    from oic_parallel_collector import build_selected_task_plan

    try:
        original = json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return {
            "storage_version": APPLIED_STORAGE_VERSION,
            "revision": uuid.uuid4().hex,
            "next_query_sequence": 1,
            "queries": [],
        }, False

    if isinstance(original, list):
        raw_queries = original
        document = {}
    elif isinstance(original, dict):
        document = original
        raw_queries = document.get("queries")
        if raw_queries is None and isinstance(document.get("query"), dict):
            raw_queries = [document]
        if not isinstance(raw_queries, list):
            raise ValueError("Invalid applied_queries.json: expected a queries array")
    else:
        raise ValueError("Invalid applied_queries.json: expected an object or array")

    reserved = set()
    for raw_entry in raw_queries:
        if not isinstance(raw_entry, dict):
            continue
        possible_query = raw_entry.get("query") or raw_entry.get("config")
        if not isinstance(possible_query, dict):
            possible_query = raw_entry
        for candidate in (raw_entry.get("query_id"), possible_query.get("query_id")):
            if _applied_query_number(candidate) is not None:
                reserved.add(candidate)

    stored_sequence = document.get(
        "next_query_sequence", document.get("next_id", 1))
    try:
        sequence = max(1, int(stored_sequence))
    except (TypeError, ValueError):
        sequence = 1
    sequence = max(sequence, (max(
        (_applied_query_number(qid) for qid in reserved), default=0) or 0) + 1)

    normalized = []
    seen = set()
    for index, raw_entry in enumerate(raw_queries, start=1):
        if not isinstance(raw_entry, dict):
            raise ValueError(f"Applied Query item #{index} is not an object")

        query = raw_entry.get("query")
        if not isinstance(query, dict):
            query = raw_entry.get("config")
        if not isinstance(query, dict) and all(
            key in raw_entry for key in ("code", "cube", "x", "y", "measures")
        ):
            query = raw_entry
        if not isinstance(query, dict):
            raise ValueError(
                f"Applied Query item #{index} has no query/config; "
                "original file was not changed"
            )

        config = dict(query)
        if "cube_type" not in config:
            cube = str(config.get("cube") or "")
            config["cube_type"] = next(
                (kind for kind in ("UY", "AY") if cube.endswith("_" + kind)), "FY")

        query_id = raw_entry.get("query_id") or config.get("query_id")
        if _applied_query_number(query_id) is None or query_id in seen:
            while f"Q{sequence:03d}" in reserved or f"Q{sequence:03d}" in seen:
                sequence += 1
            query_id = f"Q{sequence:03d}"
            sequence += 1

        config["query_id"] = query_id
        try:
            validate_query(config)
        except (ValueError, TypeError, KeyError) as exc:
            raise ValueError(
                f"Applied Query {query_id} (item #{index}) cannot be migrated: {exc}; "
                "original file was not changed"
            ) from exc

        # Old plans have different allocation keys; always regenerate them
        # from the actual validated query if stale or structurally different.
        expected_plan = build_selected_task_plan(config)
        plan = raw_entry.get("task_plan")
        if (not isinstance(plan, dict) or
                plan.get("query_hash") != expected_plan["query_hash"] or
                plan.get("assignments") != expected_plan["assignments"]):
            plan = expected_plan

        normalized.append({
            "query_id": query_id,
            "query": config,
            "task_plan": plan,
            "applied_at": raw_entry.get("applied_at")
            if isinstance(raw_entry.get("applied_at"), str)
            else datetime.now(timezone.utc).isoformat(),
        })
        seen.add(query_id)

    sequence = max(sequence, max(
        (_applied_query_number(value) for value in seen), default=0) + 1)
    revision = document.get("revision")
    if not isinstance(revision, str) or not revision:
        revision = uuid.uuid4().hex
    result = {
        "storage_version": APPLIED_STORAGE_VERSION,
        "revision": revision,
        "next_query_sequence": sequence,
        "queries": normalized,
    }
    return result, result != original


def save_applied_queries(path: Path, document: dict, *,
                         backup_legacy: bool = False) -> None:
    """Atomic replacement; first migration keeps the byte-for-byte old JSON."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if backup_legacy and path.exists():
        backup = path.with_name(
            f"{path.stem}.backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}_"
            f"{uuid.uuid4().hex[:8]}{path.suffix}")
        shutil.copy2(path, backup)
    payload = dict(document)
    payload["storage_version"] = APPLIED_STORAGE_VERSION
    payload["revision"] = uuid.uuid4().hex
    temporary = path.with_name(path.name + "." + uuid.uuid4().hex + ".tmp")
    try:
        temporary.write_text(
            json.dumps(payload, ensure_ascii=False, indent=2) + "\n",
            encoding="utf-8")
        os.replace(temporary, path)
    finally:
        temporary.unlink(missing_ok=True)
    document.update(payload)


JOB_LIST_PATH = BASE_DIR / "output" / "applied_jobs.json"


def read_applied_jobs(path=JOB_LIST_PATH):
    from oic_all_dim_prepare import normalize_settings
    try:
        data=json.loads(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        return {"storage_version":1,"revision":None,"next_job_sequence":1,"jobs":[]}
    if not isinstance(data,dict) or data.get("storage_version")!=1 or not isinstance(data.get("jobs"),list):
        raise ValueError("Invalid applied_jobs.json")
    seen=set()
    preparations=set()
    for job in data["jobs"]:
        jid=job["job_id"]
        if not re.fullmatch(r"J[0-9]{3,}",jid) or jid in seen:
            raise ValueError("Invalid or duplicate job ID")
        seen.add(jid)
        prep=job.get("preparation_id")
        if prep and prep in preparations:
            raise ValueError("Duplicate preparation reference")
        if prep:
            preparations.add(prep)
        job["config"]=normalize_settings(job["config"])
        if job["status"] not in ("PENDING","READY") or (job["status"]=="READY" and not job.get("preparation_id")):
            raise ValueError(f"{jid}: invalid job status")
    data["next_job_sequence"]=max(int(data.get("next_job_sequence",1)),max((int(j[1:])+1 for j in seen),default=1))
    return data


def save_applied_jobs(path,data):
    path.parent.mkdir(parents=True,exist_ok=True)
    data["storage_version"]=1
    data["revision"]=uuid.uuid4().hex
    temp=path.with_name(path.name+"."+uuid.uuid4().hex+".tmp")
    try:
        temp.write_text(json.dumps(data,ensure_ascii=False,indent=2)+"\n",encoding="utf-8")
        os.replace(temp,path)
    finally:
        temp.unlink(missing_ok=True)


def job_config_identity(config):
    from oic_all_dim_prepare import normalize_settings
    return json.dumps(normalize_settings(config),sort_keys=True,separators=(",",":"))


def next_job_id(data):
    jid=f"J{data['next_job_sequence']:03d}"
    data["next_job_sequence"]+=1
    return jid


def legacy_plan_candidates(catalogs,jobs):
    import sqlite3
    from types import SimpleNamespace
    from oic_all_dim_prepare import normalize_settings
    from oic_all_dim import execution_plan_matches
    path=BASE_DIR/"output"/"oic_all_dim"/"oic.db"
    if not path.is_file():
        return []
    conn=sqlite3.connect(path.resolve().as_uri()+"?mode=ro",uri=True,timeout=2)
    conn.row_factory=sqlite3.Row
    try:
        used={j.get("preparation_id") for j in jobs}
        result=[]
        for row in conn.execute("SELECT * FROM oic_preparations WHERE status='READY' ORDER BY created_at DESC"):
            pid=row["id"]
            if pid in used or not execution_plan_matches(SimpleNamespace(conn=conn),row,catalogs):
                continue
            summary=json.loads(row["summary_json"])
            if str(summary.get("job_id") or "").startswith("ALL-"):
                continue
            config=normalize_settings(summary["plan_settings"])
            config["scope"]=[k for k in catalogs if conn.execute(
                "SELECT 1 FROM oic_jobs WHERE prep=? AND cube=? LIMIT 1",(pid,k)).fetchone()]
            result.append((pid,config,summary.get("job_id")))
        return result
    finally:
        conn.close()


def adopt_job_reference(data,prep,config,original_id=None):
    if any(j.get("preparation_id")==prep or job_config_identity(j["config"])==job_config_identity(config)
           for j in data["jobs"]):
        raise ValueError("Plan or configuration already exists in job list")
    now=datetime.now(timezone.utc).isoformat()
    if original_id:
        if not re.fullmatch(r"J[0-9]{3,}",original_id) or any(j["job_id"]==original_id for j in data["jobs"]):
            raise ValueError("Original job ID conflicts with an existing job")
        jid=original_id
        data["next_job_sequence"]=max(data["next_job_sequence"],int(jid[1:])+1)
    else:
        jid=next_job_id(data)
    data["jobs"].append(dict(job_id=jid,config=config,status="READY",preparation_id=prep,
        created_at=now,updated_at=now,error=None))
    return jid


def job_has_failed(prep):
    import sqlite3
    path=BASE_DIR/"output"/"oic_all_dim"/"oic.db"
    if not prep or not path.is_file():
        return False
    conn=sqlite3.connect(path.resolve().as_uri()+"?mode=ro",uri=True,timeout=2)
    try:
        return bool(conn.execute("SELECT 1 FROM oic_requests WHERE prep=? AND status='FAILED' LIMIT 1",(prep,)).fetchone())
    finally:
        conn.close()


def job_statuses(jobs):
    import sqlite3
    from oic_all_dim import process_alive
    path=BASE_DIR/"output"/"oic_all_dim"/"oic.db"
    if not path.is_file():
        return {}
    conn=sqlite3.connect(path.resolve().as_uri()+"?mode=ro",uri=True,timeout=2)
    try:
        result={}
        for job in jobs:
            prep=job.get("preparation_id")
            if not prep:
                continue
            row=conn.execute("SELECT status,summary_json FROM oic_preparations WHERE id=?",(prep,)).fetchone()
            if not row or row[0]!="READY":
                result[job["job_id"]]="PLAN REQUIRED"
                continue
            counts=dict(conn.execute("SELECT status,count(*) FROM oic_requests WHERE prep=? GROUP BY status",(prep,)))
            run=conn.execute("SELECT state,supervisor_pid,supervisor_created,auth_json FROM oic_runs WHERE prep=? ORDER BY created_at DESC LIMIT 1",(prep,)).fetchone()
            if run and run[0] in ("RUNNING","STARTING","STOPPING"):
                state=run[0] if process_alive(run[1],run[2]) else "RECOVERY REQUIRED"
                auth=json.loads(run[3] or "{}").get("state")
                if state=="RUNNING" and auth not in (None,"IDLE"):
                    state=auth
            elif any(counts.get(k) for k in ("PENDING","RETRY","RUNNING")):
                state="STOPPED" if run else "READY"
            elif any(counts.get(k) for k in ("FAILED","NEEDS_REPREPARE")):
                state="PARTIAL"
            else:
                done=counts.get("COMMITTED",0)+counts.get("EMPTY",0)
                export=json.loads(row[1] or "{}").get("excel_export",{})
                root=path.parent/"excel"/prep[:12]
                files=list(root.glob("*.xlsx"))
                state="COMPLETED" if done and export.get("status")=="SAVED" and export.get("requests")==done and export.get("total_requests")==done and export.get("files",0)>0 and len(files)==export["files"] else "EXPORT REQUIRED" if done else "PLAN INCOMPLETE"
            result[job["job_id"]]=state
        return result
    finally:
        conn.close()


# ============================================================
# TERMINAL APPLICATION
# ============================================================

def launch_terminal_ui(args, return_app: bool = False):
    try:
        from rich.markup import escape as rich_escape
        from rich.text import Text

        from textual import work
        from textual.binding import Binding
        from textual.css.query import NoMatches
        from textual.app import App, ComposeResult
        from textual.containers import Horizontal, Vertical
        from textual.widgets import (
            Button,
            Checkbox,
            DataTable,
            Footer,
            Header,
            Input,
            Label,
            ProgressBar,
            RichLog,
            Static,
            Select,
            Tree,
            OptionList,
        )

    except ImportError as exc:
        raise RuntimeError(
            "Install dependencies: "
            "python -m pip install -U curl_cffi textual rich"
        ) from exc

    class CredentialInput(Input):
        BINDINGS = [Binding("ctrl+a","select_all","Select all",show=False,priority=True)]

        def action_select_all(self):
            self.selection = type(self.selection)(0,len(self.value))


    # Presentation only: keep cube codes, configuration and operation handlers unchanged.
    year_labels={"FY":"ปีบัญชี","UY":"ปีรับประกัน","AY":"ปีอุบัติเหตุ"}
    category_labels={code:profile["name"] for code,profile in QUERY_PROFILES.items()}
    button_style="""
        Button { height: 3; min-width: 6; background: #202C36; color: #DCE5EC;
                 border: solid #344551; padding: 0 1; }
        Button:hover { background: #2C3944; border: solid #526777; }
        Button:focus { border: solid #8DC6DD; color: #FFFFFF; text-style: none; }
        Button.-success { background: #315D73; color: #FFFFFF; border: solid #527E95; }
        Button.-success:hover { background: #386C84; }
        Button.-error { background: #4A3038; color: #F0C8CC; border: solid #76505A; }
        Button.-error:hover { background: #603B44; }
        Button.-success:focus, Button.-error:focus { border: solid #8DC6DD; }
        Button:disabled { opacity: 0.5; }
        Input { background: #141E27; color: #DCE5EC; border: solid #30404D; }
        Input:focus { border: solid #8DC6DD; }
        OptionList { background: #141E27; color: #DCE5EC; }
        OptionList > .option-list--option-highlighted { background: #203B4C; color: #DCE5EC; }
    """

    def apply_ui_layout(app,width,height):
        # Width and height are terminal cells, not pixels or font size.
        mode="compact" if width<100 or height<28 else "standard" if width<140 or height<40 else "expanded"
        narrow=width<100
        layout=(mode,narrow)
        if getattr(app,"_ui_layout",None)==layout:
            return False
        app._ui_layout=layout
        for key in ("compact","standard","expanded"):
            app.screen.set_class(mode==key,key+"_layout")
        app.screen.set_class(narrow,"narrow_layout")
        return True

    def cube_caption(cube):
        code,kind=cube.split("/",1)
        return category_labels.get(code,code)+" / "+year_labels.get(kind,kind)

    class OICJobDesigner(App):
        TITLE="OIC | Job Designer"
        CSS=button_style+"""
        Screen { background: #0D141B; color: #DCE5EC; }
        Header, Footer { background: #141E27; }
        #job_workspace { padding: 0 1; height: 1fr; overflow-y: auto; align: center top; }
        #job_content { width: 1fr; max-width: 150; height: auto; }
        #job_title { height: 2; color: #DCE5EC; text-style: bold; }
        .job_section { height: auto; border-top: solid #30404D; padding: 0 1; margin-top: 1; }
        .job_heading { height: 1; color: #9AB4C4; text-style: bold; }
        .job_row { height: 3; }
        .job_row Label { width: 1fr; height: 3; content-align: left middle; }
        .job_row Input { width: 1fr; height: 3; background: #141E27; }
        #job_config { layout: grid; grid-size: 3; grid-rows: 4; grid-gutter: 0 1; height: 8; }
        .job_config_field { height: 4; }
        .job_config_field Label { height: 1; color: #aebdc6; }
        .job_config_field Input { height: 3; background: #141E27; }
        .expanded_layout #job_config { grid-size: 5; height: 4; }
        .narrow_layout #job_config { grid-size: 2; grid-rows: 5; height: 15; }
        .narrow_layout .job_config_field { height: 5; }
        .narrow_layout .job_config_field Label { height: 2; }
        .job_row Button { width: 1fr; min-width: 4; margin-right: 1; }
        #scope_toolbar { height: 3; align: right middle; }
        #scope_toolbar Button { width: 14; margin-left: 1; }
        #scope_matrix { height: auto; min-height: 18; overflow-x: auto; }
        .scope_row { min-width: 72; }
        .scope_row Button { margin-right: 1; border: solid #30404D; }
        .scope_row .scope_category { width: 2fr; }
        .scope_row Button.scope_header { background: #141E27; color: #A8C0D0; }
        .scope_row Button.scope_header:hover { background: #2C3944; }
        .scope_row Button.scope_on { background: #203B4C; color: #B9DCEB; border: solid #527E95; }
        .scope_row Button.scope_on:hover { background: #29485A; }
        .scope_row Button.scope_missing { color: #DFBF86; }
        .scope_row Button:disabled { background: #151D24; color: #8295A5; }
        .scope_row Button:focus { border: solid #8DC6DD; }
        #scope_hint, #job_designer_summary, #job_designer_error, #job_measures { height: auto; color: #A8C0D0; }
        #job_designer_error { color: #ed9898; }
        #job_actions { height: 4; margin-top: 1; border-top: solid #30404D; align: left middle; }
        #jc_reset, #jc_cancel { width: 12; }
        #jc_apply { width: 16; margin-left: 1; }
        #job_action_spacer { width: 1fr; }
        #jc_legacy { width: 1fr; }
        #jc_adopt { width: 16; }
        .compact_layout .job_section { margin-top: 0; }
        .narrow_layout #jc_reset, .narrow_layout #jc_cancel { width: 10; }
        .narrow_layout #jc_apply { width: 12; }
        .compact_layout #job_workspace { padding: 0; }
        .narrow_layout .scope_row Button { margin-right: 0; padding: 0; min-width: 4; }
        .narrow_layout .scope_row .scope_category { width: 2fr; }
        """
        def __init__(self):
            super().__init__()
            from oic_all_dim_prepare import load_all_catalogs,plan_settings
            self.path=Path(args.jobs_file).resolve()
            self.edit_id=args.edit_job
            self.catalogs=load_all_catalogs()
            self.available=[k for k,(p,c,f) in self.catalogs.items()
                            if p["availability"]=="AVAILABLE"]
            self.defaults=plan_settings()
            self.document=read_applied_jobs(self.path)
            self.original=next((j for j in self.document["jobs"] if j["job_id"]==self.edit_id),None)
            if self.edit_id and not self.original:
                raise ValueError("Job no longer exists")
            self.initial=self.original["config"] if self.original else self.defaults
            self.legacy=legacy_plan_candidates(self.catalogs,self.document["jobs"]) if not self.edit_id else []
            self.scope_selection=set()

        def compose(self):
            yield Header()
            with Vertical(id="job_workspace"):
                with Vertical(id="job_content"):
                    yield Static("OIC / JOB DESIGNER  |  "+(self.edit_id or "NEW JOB"),id="job_title",markup=False)
                    with Vertical(classes="job_section"):
                        yield Static("01 / REQUEST CONFIGURATION",classes="job_heading")
                        with Vertical(id="job_config"):
                            for key,label in (("workers","Workers"),("years_per_request","Years per Request"),
                                              ("members_per_request","Members per Request"),("timeout","Timeout (s)"),("delay","Delay (s)")):
                                with Vertical(classes="job_config_field"):
                                    yield Label(label)
                                    yield Input(str(self.initial[key]),id="jc_"+key)
                        yield Static("Measures: All executable",id="job_measures")
                    with Vertical(classes="job_section"):
                        yield Static("02 / COLLECTION SCOPE",classes="job_heading")
                        with Horizontal(id="scope_toolbar"):
                            yield Button("SELECT ALL",id="jc_all")
                            yield Button("CLEAR",id="jc_clear")
                        with Vertical(id="scope_matrix"):
                            with Horizontal(classes="job_row scope_row"):
                                yield Label("Insurance Type",classes="scope_category")
                                for kind in CUBE_TYPES:
                                    yield Button(year_labels[kind],id="jc_col_"+kind,classes="scope_header")
                            for code in category_labels:
                                with Horizontal(classes="job_row scope_row"):
                                    yield Button(category_labels[code],id="jc_row_"+code,classes="scope_category scope_header")
                                    for kind in CUBE_TYPES:
                                        cube=f"{code}/{kind}"
                                        p,c,f=self.catalogs.get(cube,({}, {}, []))
                                        missing=cube in self.available and not (c.get("web_scope_ready") and f)
                                        label="SELECT" if cube in self.available else "UNAVAILABLE" if p.get("availability")=="NOT_AVAILABLE" else "UNKNOWN"
                                        yield Button(label,id="jc_cube_"+code+"_"+kind,disabled=cube not in self.available,
                                                     classes="scope_missing" if missing else "")
                        yield Static("Select individual cubes, rows or columns. | * Catalog required",id="scope_hint")
                    with Vertical(classes="job_section"):
                        yield Static("03 / CONFIGURATION SUMMARY",classes="job_heading")
                        yield Static("",id="job_designer_summary",markup=False)
                        yield Static("",id="job_designer_error",markup=False)
                        if self.legacy:
                            with Horizontal(classes="job_row"):
                                yield Select([(f"Plan {i} | Workers {c['workers']} | Members per Request {c['members_per_request']} | Cubes {len(c['scope'])}",pid)
                                              for i,(pid,c,_) in enumerate(self.legacy,1)],
                                             prompt="Select saved plan",id="jc_legacy")
                                yield Button("ADOPT PLAN",id="jc_adopt")
                    with Horizontal(id="job_actions"):
                        yield Button("RESET",id="jc_reset")
                        yield Static("",id="job_action_spacer")
                        yield Button("CANCEL",id="jc_cancel")
                        yield Button("APPLY",id="jc_apply",variant="success")
            yield Footer()

        def on_mount(self):
            apply_ui_layout(self,self.size.width,self.size.height)
            self.set_scope(self.initial.get("scope") or self.available)
            missing=set(self.initial.get("scope") or ())-set(self.available)
            if missing:
                self.query_one("#job_designer_error",Static).update("Saved scope unavailable: "+", ".join(cube_caption(k) for k in sorted(missing)))

        def on_resize(self,event):
            if self.is_mounted:
                apply_ui_layout(self,event.size.width,event.size.height)

        def cube_widget(self,cube):
            return self.query_one("#jc_cube_"+cube.replace("/","_"),Button)

        def selected_scope(self):
            return [cube for cube in self.available if cube in self.scope_selection]

        def set_scope(self,scope):
            self.scope_selection=set(scope)&set(self.available)
            for cube in self.available:
                widget=self.cube_widget(cube)
                selected=cube in self.scope_selection
                widget.set_class(selected,"scope_on")
                p,c,f=self.catalogs[cube]
                missing=not (c.get("web_scope_ready") and f)
                widget.set_class(missing,"scope_missing")
                widget.label=("✓ SELECTED" if selected else "SELECT")+(" *" if missing else "")
            for prefix,groups in (("jc_row_",category_labels),("jc_col_",year_labels)):
                for group,label in groups.items():
                    keys={k for k in self.available if k.startswith(group+"/") or k.endswith("/"+group)}
                    widget=self.query_one("#"+prefix+group,Button)
                    widget.disabled=not keys
                    selected=keys & self.scope_selection
                    # Aggregate selection is indicated by a symbol, not a colored header.
                    marker="✓ " if keys and selected==keys else "− " if selected else "○ "
                    widget.label=marker+label if keys else label
            self.update_summary()

        def toggle_scope(self,keys):
            keys=set(keys)&set(self.available)
            if not keys:
                return
            self.set_scope(self.scope_selection-keys if keys<=self.scope_selection else self.scope_selection|keys)

        def build_config(self):
            from oic_all_dim_prepare import plan_settings
            read=lambda k:self.query_one("#jc_"+k,Input).value
            return plan_settings(int(read("workers")),int(read("years_per_request")),
                int(read("members_per_request")),int(read("timeout")),float(read("delay")),self.selected_scope())

        def update_summary(self):
            if not self.is_mounted:
                return
            scope=self.selected_scope()
            try:
                c=self.build_config()
                label=(f"Workers: {c['workers']} | Years per Request: {c['years_per_request']} | Members per Request: {c['members_per_request']}\n"
                       f"Timeout: {c['timeout']}s | Delay: {c['delay']}s")
                valid=True
            except (ValueError,OverflowError):
                label="Check configuration and select at least one cube."
                valid=False
            missing=sum(not (self.catalogs[k][1].get("web_scope_ready") and self.catalogs[k][2]) for k in scope)
            self.query_one("#job_designer_summary",Static).update(
                f"{label}\nSelected Cubes: {len(scope)}/{len(self.available)} | Unavailable or Unknown: {15-len(self.available)} | Catalog required: {missing}")
            self.query_one("#jc_apply",Button).disabled=not valid

        def on_input_changed(self,event):
            self.update_summary()

        def apply_job(self):
            from oic_all_dim import supervisor_lock
            try:
                config=self.build_config()
                with supervisor_lock(), applied_list_write_lock(self.path):
                    data=read_applied_jobs(self.path)
                    old=next((j for j in data["jobs"] if j["job_id"]==self.edit_id),None)
                    if self.edit_id and (not old or old!=self.original):
                        raise ValueError("Job changed; reopen designer")
                    if old and old.get("preparation_id") and set(old["config"].get("scope") or self.available)!=set(config["scope"]) and old["status"]=="READY":
                        raise ValueError("Prepared job scope cannot change; create a new job")
                    if any(j["job_id"]!=self.edit_id and job_config_identity(j["config"])==job_config_identity(config) for j in data["jobs"]):
                        raise ValueError("Duplicate job configuration")
                    overlap=[j["job_id"] for j in data["jobs"] if j["job_id"]!=self.edit_id
                             and set(j["config"].get("scope") or self.available)&set(config["scope"])]
                    confirmation=(data["revision"],job_config_identity(config))
                    if overlap and (not old or old["config"]!=config) and getattr(self,"overlap_confirmation",None)!=confirmation:
                        self.overlap_confirmation=confirmation
                        self.query_one("#job_designer_error",Static).update(
                            "Scope overlaps "+", ".join(overlap)+". A new job may collect duplicate data. Press APPLY again to confirm.")
                        return
                    now=datetime.now(timezone.utc).isoformat()
                    if old:
                        if old["config"]==config and not job_has_failed(old.get("preparation_id")):
                            self.exit()
                            return
                        old.update(config=config,status="PENDING",updated_at=now,error=None)
                    else:
                        data["jobs"].append(dict(job_id=next_job_id(data),config=config,status="PENDING",
                            preparation_id=None,created_at=now,updated_at=now,error=None))
                    save_applied_jobs(self.path,data)
                self.exit()
            except Exception as exc:
                self.show_job_error(exc)

        def show_job_error(self,exc):
            # Preserve diagnostic detail in the developer log, not the UI.
            known=("Job changed; reopen designer",
                   "Prepared job scope cannot change; create a new job",
                   "Duplicate job configuration",
                   "Select an available saved preparation")
            self.log.error(f"{type(exc).__name__}: {exc}")
            message=str(exc) if str(exc) in known else "Unable to save or adopt the plan. Check configuration and active operations."
            self.query_one("#job_designer_error",Static).update(message)

        def adopt_plan(self):
            from oic_all_dim import supervisor_lock
            try:
                pid=self.query_one("#jc_legacy",Select).value
                with supervisor_lock(),applied_list_write_lock(self.path):
                    data=read_applied_jobs(self.path)
                    candidates={pid:(config,jid) for pid,config,jid in legacy_plan_candidates(self.catalogs,data["jobs"])}
                    if pid not in candidates:
                        raise ValueError("Select an available saved preparation")
                    adopt_job_reference(data,pid,*candidates[pid])
                    save_applied_jobs(self.path,data)
                self.exit()
            except Exception as exc:
                self.show_job_error(exc)

        def on_button_pressed(self,event):
            key=event.button.id or ""
            if key.startswith("jc_cube_"):
                self.toggle_scope([key.removeprefix("jc_cube_").replace("_","/")])
            elif key.startswith("jc_row_") or key.startswith("jc_col_"):
                group=key.rsplit("_",1)[-1]
                self.toggle_scope(k for k in self.available if k.startswith(group+"/") or k.endswith("/"+group))
            elif key=="jc_adopt":
                self.adopt_plan()
            elif key=="jc_apply":
                self.apply_job()
            elif key=="jc_cancel":
                self.exit()
            elif key=="jc_all":
                self.set_scope(self.available)
            elif key=="jc_clear":
                self.set_scope([])
            elif key=="jc_reset":
                for name in ("workers","years_per_request","members_per_request","timeout","delay"):
                    self.query_one("#jc_"+name,Input).value=str(self.defaults[name])
                self.query_one("#job_designer_error",Static).update("")
                self.set_scope(self.available)


    class OICApp(App):
        TITLE = "OIC XMLA Collector"
        SUB_TITLE = "Insurance Data Workspace"

        BINDINGS = [
            ("ctrl+r", "reload_config", "Reload"),
            ("ctrl+d", "start_collection", "Collect"),
            ("ctrl+s", "stop_collection", "Stop"),
            ("ctrl+o", "open_output", "Output"),
            ("ctrl+q", "quit", "Quit"),
            Binding("a", "field_to_x", "X Axis", show=False),
            Binding("s", "field_to_y", "Y Axis", show=False),
        ]

        CSS = button_style+"""
        Screen { background: #0D141B; color: #DCE5EC; }
        Header, Footer { background: #141E27; color: #DCE5EC; }
        #workspace { height: 1fr; padding: 0 1; overflow-y: auto; }
        #brand_row { height: 3; margin-top: 1; background: #141E27; }
        #brand { width: 1fr; height: 3; padding: 0 1; border-left: thick #5B9DB8;
                 content-align: left middle; text-style: bold; color: #DCE5EC; }
        #brand_row Button { width: auto; margin-left: 1; }
        #auth_row { height: 8; margin-top: 1; }
        .auth_panel { width: 1fr; height: 1fr; padding: 0 1;
                      background: #141E27; border: solid #30404D; }
        #auth_row .auth_panel { margin-right: 1; }
        #auth_row #auth_action { margin-right: 0; }
        .auth_heading, .section_title { height: 1; color: #9AB4C4; text-style: bold; }
        .auth_content { height: auto; color: #d5e1e6; }
        #auto_auth { width: 16; }
        #settings_panel { display: none; height: auto; margin-top: 1; padding: 0 1 1 1;
                          border: solid #30404D; background: #141E27; }
        #auth_details { height: auto; color: #aebdc6; }
        #credentials { height: 5; }
        .credential_group { width: 1fr; margin-right: 1; }
        .input_label { height: 1; color: #96a8b4; text-style: bold; }
        .input_hint { height: auto; color: #8599a5; }
        Input { height: 3; background: #141E27; color: #e5ebed; border: tall #30404D; }
        Input:focus { border: tall #8DC6DD; }
        .credential_editor { height: 3; }
        .credential_editor Input { width: 1fr; }
        .credential_editor Button { width: 8; min-width: 7; }
        #config_row { height: 4; }
        #output_group, #category_group { width: 1fr; }
        #output_group { margin-right: 1; }
        #cube_select { width: 1fr; }
        #categories, #catalog_panel, #summary { display: none; }
        .actions { height: 3; }
        .actions Button { width: 1fr; margin-right: 1; }
        .section { height: auto; margin-top: 1; padding: 0 1 1 1;
                   border: solid #30404D; background: #101920; }
        #data_summary { height: auto; }
        #catalog_status, #member_status { width: 1fr; height: auto; padding: 0 1; color: #aebdc6; }
        #catalog_status { border-right: solid #30404D; }
        .narrow_layout #data_summary { layout: vertical; height: auto; }
        .narrow_layout #catalog_status { border-right: none; }
        .narrow_layout #catalog_status, .narrow_layout #member_status { width: 1fr; padding: 0; }
        #cube_matrix { height: auto; color: #DCE5EC; }
        #job_header { height: 3; align: left middle; }
        #job_header .section_title { width: 1fr; }
        #job_header Button { width: auto; margin-left: 1; }
        #job_lists { height: 8; min-height: 5; }
        .expanded_layout #job_lists { height: 10; }
        .compact_layout #job_lists { height: 6; }
        #applied_panel, #pending_panel { width: 1fr; height: 1fr; border: solid #30404D;
                                        background: #141E27; padding: 0 1; }
        #applied_panel { margin-right: 1; }
        #applied_title, #pending_job_title { height: 1; color: #9AB4C4; text-style: bold; }
        #applied_query_list, #pending_job_list { height: 1fr; overflow-y: auto; }
        #selected_query_summary { height: auto; color: #9fb0ba; }
        #execution_actions, #selection_actions { height: 3; }
        #execution_actions Button, #selection_actions Button { width: 1fr; margin-right: 1; }
        #force_stop { display: none; }
        #progress_panel { height: auto; padding: 0 1; }
        #monitor_body { height: auto; align: left middle; }
        #monitor_info { width: 1fr; height: auto; }
        #status { height: auto; min-height: 1; color: #c7d3da; }
        #collection_metrics { height: auto; color: #91d1e3; }
        #progress { width: 1fr; height: 1; }
        #progress Bar { width: 1fr; }
        #monitor_actions { width: auto; height: 3; align: right middle; }
        #monitor_actions Button { width: 14; margin-left: 1; }
        .operation_idle #collection_metrics, .operation_idle #progress { display: none; }
        .compact_layout .section { margin-top: 0; padding: 0 1; }
        .compact_layout #activity_panel { min-height: 4; }
        .narrow_layout #auth_row, .narrow_layout #job_lists,
        .narrow_layout #credentials, .narrow_layout #config_row { layout: vertical; height: auto; }
        .narrow_layout .auth_panel { width: 1fr; height: auto; min-height: 5; margin-right: 0; }
        .narrow_layout #auth_action { height: auto; }
        .narrow_layout #applied_panel, .narrow_layout #pending_panel { width: 1fr; height: 7; margin-right: 0; }
        .narrow_layout .credential_group, .narrow_layout #output_group, .narrow_layout #category_group { height: 4; width: 1fr; }
        .narrow_layout .actions, .narrow_layout #execution_actions, .narrow_layout #selection_actions {
            layout: grid; grid-size: 2; grid-rows: 3; grid-gutter: 0 1; height: 6;
        }
        .narrow_layout .actions Button, .narrow_layout #execution_actions Button,
        .narrow_layout #selection_actions Button { margin-right: 0; }
        .narrow_layout #monitor_actions Button { width: 12; }
        .narrow_layout #monitor_body { layout: vertical; height: auto; }
        .narrow_layout #monitor_actions { width: 1fr; }
        #activity_panel { height: 1fr; min-height: 6; margin-top: 1; border: solid #30404D; background: #101920; }
        #activity_title { height: 1; padding-left: 1; background: #141E27; color: #9AB4C4; text-style: bold; }
        #activity { height: 1fr; padding: 0 1; background: #101920; }
        """

        # ====================================================
        # STATE
        # ====================================================

        def __init__(self):
            super().__init__()

            self.config = {}
            self.selected_code = "MV"
            self.catalog_snapshot = {}
            self.member_inventory = {"prep": None, "cubes": {}}
            self.prepare_running = False
            self.field_catalog = {}
            self.selected_field = None
            self.field_rows = {}
            self.axis_x = []
            self.axis_y = []
            self.selected_measures = []
            self.active_run = None
            self.last_run_path = None
            self.applied_config = None
            self.applied_queries = []
            self.applied_jobs = []
            self.job_revision = None
            self.job_states = {}
            self.active_job_id = None
            self.collect_all_selection = getattr(args, "collect_all_selection", None)
            self.collect_all_active = self.collect_all_selection is not None
            self.collect_all_attempted = set()
            from oic_all_dim import schedule_config
            self.schedule_armed = self.collect_all_active and schedule_config()[0]
            self.schedule_paused = False
            self.schedule_retry_phase = None
            self.active_selection_id = None
            self.selection_revision = None
            self.batch_process = None
            self.query_states = {}
            self.force_confirm_until = 0
            self.catalog_running = False
            self.catalog_statuses = {}

            self.busy = False
            self.stop_event = threading.Event()

            self.cookie_state = "NOT CHECKED"
            self.cookie_message = ""
            self.cookie_checked_at = "—"

            self.active_token = ""

            self.auth_sequence = 0
            self.auth_timer = None
            self.auth_check_running = False
            self.auth_operation = "IDLE"
            self.prepare_unresolved = 0

            self.last_cookie_value = ""
            self.last_token_value = ""

            self.last_env_signature = None
            self.dirty = False

            self.rows_by_code = {
                code: 0
                for code in PROFILES
            }

            self.state_by_code = {
                code: "READY"
                for code in PROFILES
            }

            self.failed_count = 0
            self.last_output = None

        # ====================================================
        # LAYOUT
        # ====================================================

        def compose(self) -> ComposeResult:
            yield Header(show_clock=True)
            with Vertical(id="workspace"):
                with Horizontal(id="brand_row"):
                    yield Static("OIC / XMLA COLLECTOR  |  INSURANCE INTELLIGENCE WORKSPACE",id="brand")
                    yield Button("SETTINGS",id="settings")
                    yield Button("OUTPUT",id="open")
                with Horizontal(id="auth_row"):
                    with Vertical(classes="auth_panel"):
                        yield Static("01 / BEARER JWT",classes="auth_heading")
                        yield Static("Loading...",id="jwt_status",classes="auth_content")
                    with Vertical(classes="auth_panel"):
                        yield Static("COOKIE SESSION",classes="auth_heading")
                        yield Static("Loading...",id="cookie_status",classes="auth_content")
                    with Vertical(id="auth_action",classes="auth_panel"):
                        yield Static("AUTHENTICATION",classes="auth_heading")
                        yield Static("IDLE",id="auth_runtime",classes="auth_content")
                        yield Button("AUTO AUTH",id="auto_auth",variant="success")

                # Original inputs remain mounted for the authentication/config callbacks.
                with Vertical(id="settings_panel"):
                    yield Static("SETTINGS / CREDENTIALS & ADVANCED OPERATIONS",classes="section_title")
                    yield Static("",id="auth_details",markup=False)
                    with Horizontal(id="credentials"):
                        for name,label in (("token","OIC_BEARER_TOKEN"),("cookie","OIC_COOKIE")):
                            with Vertical(classes="credential_group"):
                                yield Label(label,classes="input_label")
                                with Horizontal(classes="credential_editor"):
                                    yield CredentialInput(placeholder="Paste "+label,password=True,id=name)
                                    yield Button("SHOW",id="show_"+name)
                                    yield Button("CLEAR",id="clear_"+name)
                    with Horizontal(id="config_row"):
                        with Vertical(id="output_group"):
                            yield Label("CUSTOM QUERY OUTPUT DIRECTORY",classes="input_label")
                            yield Input(value="output",id="output")
                        with Vertical(id="category_group"):
                            yield Label("LEGACY INSURANCE CATEGORY",classes="input_label")
                            yield Select([(code+" — "+p["name"],code) for code,p in PROFILES.items()],
                                         value="MV",allow_blank=False,id="cube_select")
                            with Horizontal(id="categories"):
                                for code in PROFILES:
                                    yield Checkbox(code,value=code in args.codes,id=f"code_{code}")
                    with Horizontal(classes="actions"):
                        yield Button("RELOAD .ENV",id="reload")
                        yield Button("SAVE .ENV",id="save")
                        yield Button("QUERY OUTPUT",id="open_query_output")
                        yield Button("REFRESH ALL",id="load_all")
                    yield Static("REFRESH ALL: Catalog → Verify Fields → Members",classes="input_hint")

                # Retain legacy callback targets without allocating visible space.
                yield Static("",id="summary")
                with Vertical(id="catalog_panel"):
                    yield Static("INSURANCE DATA CATALOG",id="catalog_title")
                    yield DataTable(id="table",cursor_type="row",zebra_stripes=True)

                with Vertical(classes="section",id="data_panel"):
                    yield Static("02 / CATALOG & MEMBER INVENTORY",classes="section_title")
                    with Horizontal(id="data_summary"):
                        yield Static("FIELD CATALOG / Local caches",id="catalog_status")
                        yield Static("MEMBER INVENTORY / NOT PREPARED",id="member_status")
                    yield Static("",id="cube_matrix",markup=False)
                    yield Static("Fields: Verified / Total | Hierarchies: Complete / Total",classes="input_hint")
                    with Horizontal(classes="actions"):
                        yield Button("REFRESH CATALOG",id="refresh_all_catalogs")
                        yield Button("VERIFY FIELDS",id="export_verified_catalog")
                        yield Button("REFRESH MEMBERS",id="prepare_all_dimensions")
                        yield Button("EXPORT CATALOG",id="export_catalog")

                with Vertical(classes="section",id="job_panel"):
                    with Horizontal(id="job_header"):
                        yield Static("03 / JOB MANAGEMENT",classes="section_title")
                        yield Button("+ QUERY",id="open_designer")
                        yield Button("+ JOB",id="open_job_designer")
                    with Horizontal(id="job_lists"):
                        with Vertical(id="applied_panel"):
                            yield Static("APPLIED — 0 QUERIES / 0 JOBS",id="applied_title")
                            yield OptionList(id="applied_query_list",compact=True,markup=False)
                        with Vertical(id="pending_panel"):
                            yield Static("PENDING JOBS — 0",id="pending_job_title")
                            yield OptionList(id="pending_job_list",compact=True,markup=False)
                    with Horizontal(id="execution_actions"):
                        yield Button("RUN QUERIES",id="run_queries",variant="success")
                        yield Button("START COLLECTION",id="start",variant="success")
                        yield Button("RESUME",id="resume_run")
                        yield Button("JOB PLAN",id="job_plan")
                    yield Static("SELECTED: NONE",id="selected_query_summary")
                    with Horizontal(id="selection_actions"):
                        yield Button("EDIT",id="edit_selected")
                        yield Button("REMOVE",id="remove_selected",variant="error")
                        yield Button("MOVE UP",id="move_selected_up")
                        yield Button("MOVE DOWN",id="move_selected_down")

                with Vertical(id="progress_panel",classes="section operation_idle"):
                    with Horizontal(id="monitor_body"):
                        with Vertical(id="monitor_info"):
                            yield Static("04 / OPERATION & COLLECTION MONITOR",classes="section_title")
                            yield Static("READY / Waiting for user action",id="status",markup=False)
                            yield Static("WORKER SLOTS — | SPEED — | ETA —",id="collection_metrics",markup=False)
                            yield ProgressBar(total=100,show_eta=False,show_percentage=True,id="progress")
                        with Horizontal(id="monitor_actions"):
                            yield Button("STOP",id="stop",variant="error")
                            yield Button("FORCE STOP",id="force_stop",variant="error")

                with Vertical(id="activity_panel"):
                    yield Static("05 / ACTIVITY LOG",id="activity_title")
                    yield RichLog(id="activity",markup=True,highlight=False,wrap=True,auto_scroll=True)
            yield Footer()

        # ====================================================
        # INITIALIZATION
        # ====================================================

        def on_resize(self,event):
            if self.is_mounted and apply_ui_layout(self,event.size.width,event.size.height):
                if self.catalog_snapshot:
                    self.update_catalog_summary()

        # Replace on_mount() inside class OICApp only.

        def on_mount(self) -> None:
            apply_ui_layout(
                self,
                self.size.width,
                self.size.height,
            )

            table = self.query_one(
                "#table",
                DataTable,
            )

            columns = [
                ("CODE", "code", 9),
                ("INSURANCE CLASS", "type", 28),
                ("CUBE", "cube", 26),
                ("ROWS", "rows", 13),
                ("RESPONSE", "size", 15),
                ("STATUS", "state", 18),
            ]

            for title, key, width in columns:
                table.add_column(
                    title,
                    key=key,
                    width=width,
                )

            for code, profile in PROFILES.items():
                table.add_row(
                    code,
                    profile["name"],
                    profile["cube"],
                    "—",
                    "—",
                    Text(
                        "READY",
                        style="#9aafbd",
                    ),
                    key=code,
                )

            self.query_one("#stop", Button).disabled = True
            self.query_one("#force_stop", Button).disabled = True

            self.select_category("MV")

            self.set_interval(
                1.0,
                self.poll_selected_run,
            )

            self.set_interval(
                1.0,
                self.poll_applied_selection,
            )

            from oic_all_dim_prepare import load_all_catalogs

            self.catalog_snapshot = load_all_catalogs()
            self.field_catalog = self.catalog_snapshot["MV/FY"][1]

            self.update_catalog_summary()
            self.reload_member_summary()

            self.reload_from_env(
                auto_check=False,
            )

            if not self.collect_all_active:
                self.adopt_legacy_plan()
            self.poll_applied_selection()
            self.reconnect_active_batch()
            self.refresh_selection_actions()

            self.info(
                "Terminal UI initialized.",
                "success",
            )

            self.info(
                "JWT expiry is inspected locally. "
                "Cookie requires GenToken verification."
            )

            # Live JWT countdown.

            self.set_interval(
                1.0,
                self.refresh_auth_cards,
            )

            # Reload Cookie and JWT without requesting GenToken.

            self.set_interval(
                3.0,
                self.watch_env_file,
            )

            # AUTO AUTH PROCESS WATCHDOG
            # Independent from collection and authentication states.

            self._auto_auth_watchdog_lock = threading.Lock()

            # Allow the initial AUTO AUTH process to start.

            self._auto_auth_next_launch = (
                time.monotonic() + 10.0
            )

            self.set_interval(
                5.0,
                self.watch_auto_auth,
            )

            self.info(
                "AUTO AUTH WATCHDOG | ENABLED | Interval: 5s",
                "success",
            )
            if self.schedule_armed:
                self.set_interval(1.0, self.watch_collection_schedule)
                self.call_after_refresh(self.watch_collection_schedule)
            elif self.collect_all_active:
                self.call_after_refresh(self.advance_collect_all)

        # ====================================================
        # LOGGING
        # ====================================================

        def info(
            self,
            message: str,
            level: str = "info",
        ) -> None:
            colors = {
                "info": "#b1c0c9",
                "success": "#79c7aa",
                "warning": "#dfbf86",
                "error": "#ed9898",
            }

            color = colors.get(
                level,
                "#b1c0c9",
            )

            timestamp = datetime.now().strftime(
                "%H:%M:%S"
            )

            self.query_one(
                "#activity",
                RichLog,
            ).write(
                f"[dim]{timestamp}[/dim]  "
                f"[color={color}]"
                f"{rich_escape(str(message))}"
                f"[/color]"
            )

        # ====================================================
        # INPUT VALUES
        # ====================================================

        def token_value(self) -> str:
            return normalize_token(
                self.query_one(
                    "#token",
                    Input,
                ).value
            )

        def cookie_value(self) -> str:
            return normalize_cookie(
                self.query_one(
                    "#cookie",
                    Input,
                ).value
            )

        def output_value(self) -> str:
            return (
                self.query_one(
                    "#output",
                    Input,
                ).value.strip()
                or "output"
            )

        # ====================================================
        # LIVE JWT / COOKIE STATUS
        # ====================================================

        def refresh_auth_cards(self) -> None:
            if not self.is_mounted:
                return
            try:
                self.query_one("#jwt_status", Static)
                self.query_one("#cookie_status", Static)
            except NoMatches:
                return

            details = jwt_info(
                self.token_value()
            )

            jwt_status = "RENEWING" if self.auth_operation == "REFRESHING" else details["status"]

            jwt_color = {
                "VALID": "#79c7aa",
                "EXPIRED": "#ed9898",
                "INVALID": "#ed9898",
                "MISSING": "#dfbf86",
                "RENEWING": "#dfbf86",
            }.get(
                jwt_status,
                "#aebdc6",
            )

            jwt_content = Text()

            jwt_content.append(
                "STATUS       ",
                style="#93a7b4",
            )

            jwt_content.append(
                jwt_status,
                style=f"bold {jwt_color}",
            )

            jwt_content.append(
                "\n"
                f"Issued At    {details['issued']}"
                "\n"
                f"Expires At   {details['expires']}"
                "\n"
                f"Lifetime     {details['lifetime']}"
                "\n"
                f"Time Left    {details['remaining']}"
                "\n"
                f"Operation    {self.auth_operation}"
            )
            from oic_all_dim import auth_status
            auth=auth_status()
            stamp=lambda key: datetime.fromtimestamp(auth[key]).strftime("%H:%M:%S") if auth.get(key) else "—"
            jwt_content.append(f"\nAuto Refresh ENABLED | Count {auth.get('refresh_count',0)} | Last {stamp('last_refresh')}")

            self.query_one(
                "#jwt_status",
                Static,
            ).update(Text.assemble((jwt_status,f"bold {jwt_color}"),"  |  "+str(details["remaining"]),
                                   "\nExpires: "+str(details["expires"]),
                                   f"\nRefreshes: {auth.get('refresh_count',0)}"))

            cookie_colors = {
                "VALID": "#79c7aa",
                "CHECKING": "#dfbf86",
                "SESSION_EXPIRED": "#ed9898",
                "REJECTED": "#ed9898",
                "ERROR": "#ed9898",
                "NOT CHECKED": "#aebdc6",
                "MISSING": "#dfbf86",
            }

            cookie_color = cookie_colors.get(
                self.cookie_state,
                "#aebdc6",
            )

            cookie_content = Text()

            cookie_content.append(
                "STATUS       ",
                style="#93a7b4",
            )

            cookie_content.append(
                self.cookie_state,
                style=f"bold {cookie_color}",
            )

            cookie_content.append(
                "\n"
                "Configured   "
                + (
                    "YES"
                    if self.cookie_value()
                    else "NO"
                )
                + "\n"
                f"Last Check   {self.cookie_checked_at}"
                "\n"
                f"Validation   {self.auth_operation}"
                "\n"
                "Expiry       Server controlled"
            )
            cookie_content.append(f"\nAuto Auth ENABLED | Re-logins {auth.get('relogin_count',0)} | Last {stamp('last_login')}")
            cookie_content.append(f"\nAttempts {auth.get('relogin_attempts',0)} | Failures {auth.get('relogin_failures',0)}")
            if auth.get("next_retry_at"):
                cookie_content.append(f"\nNext retry   {max(0,int(auth['next_retry_at']-time.time()))}s")
            if auth.get("last_failure_reason"):
                cookie_content.append(f"\nLast failure {auth['last_failure_reason']}")

            if self.cookie_message:
                cookie_content.append(
                    "\n"
                    f"Message      {self.cookie_message[:80]}"
                )

            self.query_one(
                "#cookie_status",
                Static,
            ).update(Text.assemble((self.cookie_state,f"bold {cookie_color}"),
                                    "\nLast check: "+str(self.cookie_checked_at),
                                    f"\nRe-logins: {auth.get('relogin_count',0)}"))
            self.query_one("#auth_runtime",Static).update(Text(
                f"{self.auth_operation} | AUTO ENABLED\nAttempts {auth.get('relogin_attempts',0)} | Failures {auth.get('relogin_failures',0)}"+
                (f" | Retry {max(0,int(auth['next_retry_at']-time.time()))}s" if auth.get("next_retry_at") else "")))
            self.query_one("#auth_details",Static).update(
                Text.assemble(("JWT DETAILS\n","bold #c9b996"),jwt_content,
                              ("\nCOOKIE DETAILS\n","bold #c9b996"),cookie_content))

        # ====================================================
        # CONFIGURATION LOAD
        # ====================================================

        def reload_from_env(
            self,
            auto_check: bool = True,
        ) -> None:
            if self.busy:
                return

            self.cancel_auth_timer()

            self.auth_sequence += 1

            self.config = read_env()

            token = normalize_token(
                self.config.get(
                    "OIC_BEARER_TOKEN",
                    "",
                )
            )

            cookie = normalize_cookie(
                self.config.get(
                    "OIC_COOKIE",
                    "",
                )
            )

            output = self.config.get(
                "OIC_OUTPUT_DIR",
                "output",
            ) or "output"

            # Update tracking values before assigning
            # Input.value to avoid redundant validation.

            self.last_token_value = token
            self.last_cookie_value = cookie

            self.query_one(
                "#token",
                Input,
            ).value = token

            self.query_one(
                "#cookie",
                Input,
            ).value = cookie

            self.query_one(
                "#output",
                Input,
            ).value = output

            self.active_token = ""
            self.auth_operation = "IDLE"

            self.cookie_state = (
                "NOT CHECKED"
                if cookie
                else "MISSING"
            )

            self.cookie_message = ""
            self.cookie_checked_at = "—"

            self.dirty = False

            self.last_env_signature = (
                env_signature()
            )

            self.refresh_auth_cards()

            self.info(
                f"Loaded {ENV_PATH.name} / "
                f"JWT: {jwt_info(token)['status']}"
            )

            if auto_check and cookie:
                self.schedule_auth_check(
                    delay=0.3
                )

        def action_reload_config(self) -> None:
            self.reload_from_env(
                auto_check=True
            )

        # ====================================================
        # EXTERNAL .ENV WATCHER
        # ====================================================

        def action_auto_auth(self):
            if getattr(self,"offline_operation",None):
                return
            from oic_all_dim import AUTH_RETRY_PATH,auth_status
            if self.busy or self.active_run is not None:
                if not self.stop_event.is_set() and auth_status().get("state") in ("WAITING_AUTH","AUTH_RETRY_WAIT"):
                    AUTH_RETRY_PATH.touch()
                    self.info("AUTH | Retry requested")
                return
            if self.auth_check_running:
                return
            self.cancel_auth_timer()
            self.stop_event.clear()
            self.set_busy(True)
            self.auto_auth_worker()

        @work(thread=True,group="auto-auth",exclusive=True)
        def auto_auth_worker(self):
            from oic_all_dim import run_auto_auth,auth_event
            error=None
            try:
                run_auto_auth(self.stop_event.is_set,force=True)
            except Exception as exc:
                error=getattr(exc,"kind",type(exc).__name__)
                auth_event("ERROR",last_error=error,cookie_status="NOT CHECKED")
            self.call_from_thread(self.auto_auth_finished,error)

        def auto_auth_finished(self,error):
            self.set_busy(False)
            self.sync_runtime_credentials()
            self.info("AUTH | "+("Login completed" if not error else error),"success" if not error else "warning")

        def sync_runtime_credentials(self):
            from oic_all_dim import (
                credential_values,
                auth_status,
                jwt_exp,
                AUTH_RECOVERY_STATES,
            )

            active = (
                self.busy
                or self.active_run is not None
                or self.catalog_running
            )

            # Always synchronize authentication independently
            # from self.dirty and collection state.

            signature = env_signature()

            cookie, token = credential_values()

            cookie = normalize_cookie(cookie)
            token = normalize_token(token)

            cookie_changed = False

            if signature != self.last_env_signature:

                cookie_changed = cookie != self.cookie_value()
                token_changed = token != self.token_value()

                # Update tracking values before updating inputs
                # to prevent redundant authentication requests.

                self.last_cookie_value = cookie
                self.last_token_value = token
                self.active_token = token

                if cookie_changed:
                    self.query_one("#cookie", Input).value = cookie

                if token_changed:
                    self.query_one("#token", Input).value = token

                self.last_env_signature = signature

                # Preserve self.dirty and unsaved output settings.

            # Read the authoritative shared authentication status.

            status = auth_status()
            state = status.get("state", "IDLE")
            shared_cookie_status = status.get("cookie_status")
            current_exp = jwt_exp(self.token_value())

            credentials_match = (
                self.cookie_value() == cookie
                and self.token_value() == token
            )

            auth_verified = (
                credentials_match
                and bool(cookie)
                and current_exp > 0
                and shared_cookie_status == "VALID"
                and status.get("expires") == current_exp
            )

            # Display the actual shared authentication result.

            if not self.cookie_value():

                self.cookie_state = "MISSING"
                self.cookie_message = "Cookie is missing"
                self.cookie_checked_at = "—"

            elif auth_verified:

                self.cookie_state = "VALID"
                self.cookie_message = "Shared authentication validated"

                if status.get("last_check"):
                    self.cookie_checked_at = datetime.fromtimestamp(
                        status["last_check"]
                    ).strftime("%H:%M:%S")

            elif credentials_match and shared_cookie_status in (
                "CHECKING",
                "SESSION_EXPIRED",
                "REJECTED",
                "ERROR",
                "NOT CHECKED",
                "MISSING",
            ):

                self.cookie_state = shared_cookie_status
                self.cookie_message = (
                    status.get("last_error")
                    or shared_cookie_status
                )

            elif cookie_changed:

                # Only invalidate an actual Cookie change
                # when shared validation has not been confirmed.

                self.cookie_state = "NOT CHECKED"
                self.cookie_message = "Awaiting shared authentication status"
                self.cookie_checked_at = "—"

            # Synchronize authentication operation independently.

            if state in (
                "REFRESHING",
                *AUTH_RECOVERY_STATES,
                "ERROR",
                "STOPPED",
            ):
                self.auth_operation = state

            elif state == "IDLE":
                self.auth_operation = "IDLE"

            # Log only new shared authentication events.

            event = status.get("updated_at")

            if event and event != getattr(self, "last_auth_event", None):

                self.last_auth_event = event

                self.info(
                    "AUTH | " + state,
                    "error" if state == "ERROR" else "info",
                )

            # Preserve existing manual AUTO AUTH button behavior.

            self.query_one("#auto_auth", Button).disabled = (
                bool(getattr(self, "offline_operation", None))
                or self.auth_check_running
                or (
                    active
                    and (
                        self.stop_event.is_set()
                        or state not in (
                            "WAITING_AUTH",
                            "AUTH_RETRY_WAIT",
                        )
                    )
                )
            )

            self.refresh_auth_cards()

            # Local synchronization only.
            # No GenToken, Selenium, additional timers or database changes.
            # Existing JWT expiry matching retained.
            # Windows runtime verification is still required.

        def watch_env_file(self) -> None:
            if self.auth_check_running:
                return

            # Reload shared credentials only.
            # Never trigger another GenToken request.
            self.sync_runtime_credentials()

        # ====================================================
        # SAVE .ENV
        # ====================================================

        def save_credentials(self) -> None:
            if self.busy or self.active_run is not None:
                return

            if not self.dirty:
                self.sync_runtime_credentials()
            try:
                token = self.token_value()
                cookie = self.cookie_value()

                update_env({
                    "OIC_BEARER_TOKEN": token,
                    "OIC_COOKIE": cookie,
                    "OIC_OUTPUT_DIR": self.output_value(),
                })

                self.last_env_signature = (
                    env_signature()
                )

                self.dirty = False

                self.info(
                    "Credentials saved to .env",
                    "success",
                )

                self.refresh_auth_cards()

            except OSError as exc:
                self.info(
                    f"Cannot save .env: {exc}",
                    "error",
                )

        # ====================================================
        # LIVE INPUT CHANGE EVENTS
        # ====================================================

        def on_input_changed(
            self,
            event: Input.Changed,
        ) -> None:
            input_id = event.input.id

            if input_id == "token":
                current = normalize_token(
                    event.value
                )

                if current != self.last_token_value:
                    self.last_token_value = current
                    self.auth_sequence += 1
                    self.dirty = True

                    self.refresh_auth_cards()

            elif input_id == "cookie":
                current = normalize_cookie(
                    event.value
                )

                if current == self.last_cookie_value:
                    return

                self.last_cookie_value = current
                self.dirty = True

                # Invalidate all in-flight validations
                # immediately after Cookie changes.

                self.auth_sequence += 1

                self.cancel_auth_timer()

                if not current:
                    self.cookie_state = "MISSING"
                    self.cookie_message = ""
                    self.cookie_checked_at = "—"

                else:
                    self.cookie_state = "NOT CHECKED"
                    self.cookie_message = "Waiting for validation"

                    # Debounce to avoid one request
                    # per character while typing/pasting.
                    self.schedule_auth_check(
                        delay=COOKIE_DEBOUNCE_SECONDS
                    )

                self.refresh_auth_cards()

            elif input_id == "output":
                self.dirty = True

        def on_input_submitted(
            self,
            event: Input.Submitted,
        ) -> None:
            if event.input.id == "cookie":
                self.action_check_session()

            elif event.input.id == "token":
                self.refresh_auth_cards()

        # ====================================================
        # AUTHENTICATION TIMER
        # ====================================================

        def cancel_auth_timer(self) -> None:
            if self.auth_timer is not None:
                try:
                    self.auth_timer.stop()
                except Exception:
                    pass

                self.auth_timer = None

        def schedule_auth_check(
            self,
            delay: float,
        ) -> None:
            self.cancel_auth_timer()

            self.auth_timer = self.set_timer(
                delay,
                self.action_check_session,
            )

        def periodic_session_check(self) -> None:
            if self.busy or self.catalog_running or self.auth_check_running or self.active_run is not None:
                return

            if not self.cookie_value():
                return

            self.action_check_session()

        # Add this method inside class OICApp.
        # Uses the existing launch_auto_auth() function.

        @work(
            thread=True,
            group="auto-auth-watchdog",
            exclusive=False,
            exit_on_error=False,
        )
        def watch_auto_auth(self) -> None:

            if os.name != "nt":
                return

            # Prevent overlapping watchdog executions.

            lock = self._auto_auth_watchdog_lock

            if not lock.acquire(blocking=False):
                return

            try:

                from oic_auto_auth import auto_auth_running

                # AUTO AUTH is already running.

                if auto_auth_running():
                    return

                # Prevent repeated window launches during startup.

                if time.monotonic() < self._auto_auth_next_launch:
                    return

                self.call_from_thread(
                    self.info,
                    "AUTO AUTH WATCHDOG | Process stopped. Restarting...",
                    "warning",
                )

                # Launch an independent visible terminal window.

                launch_auto_auth()

                # Allow the new process to acquire its instance lock
                # before another restart attempt.

                self._auto_auth_next_launch = (
                    time.monotonic() + 15.0
                )

            except Exception as exc:

                self._auto_auth_next_launch = (
                    time.monotonic() + 15.0
                )

                self.call_from_thread(
                    self.info,
                    f"AUTO AUTH WATCHDOG | ERROR | {type(exc).__name__}",
                    "error",
                )

            finally:

                lock.release()

            # Detects stopped processes, not frozen processes.
            # Active while Main Collector remains open.
            # Windows runtime verification is still required.

        # ====================================================
        # ASYNCHRONOUS SESSION VALIDATION
        # ====================================================

        def action_check_session(self) -> None:
            """
            Runs only after Terminal UI startup.

            Never closes the application if the session
            is invalid or expired.
            """

            self.cancel_auth_timer()

            if self.busy or self.catalog_running or self.auth_check_running or self.active_run is not None:
                return

            cookie = self.cookie_value()

            if not cookie:
                self.auth_sequence += 1
                from oic_all_dim import read_env as shared_env
                config=shared_env()
                if config.get("USER") and config.get("PASSWORD") and not getattr(self,"auto_start_attempted",False):
                    self.auto_start_attempted=True
                    self.action_auto_auth()
                    return

                self.cookie_state = "MISSING"
                self.cookie_message = "Enter OIC_COOKIE"

                self.refresh_auth_cards()
                return

            self.auth_sequence += 1

            sequence = self.auth_sequence

            self.auth_check_running = True
            self.auth_operation = "CHECKING"
            self.cookie_state = "CHECKING"
            self.cookie_message = "Contacting GenToken..."

            self.refresh_auth_cards()

            self.validate_session_worker(
                sequence,
                cookie,
            )

        @work(
            thread=True,
            group="auth-validation",
        )
        def validate_session_worker(
            self,
            sequence: int,
            cookie: str,
        ) -> None:
            """
            A separate curl_cffi Session is used for
            each validation.

            Results are applied only when the Cookie
            still matches the value being validated.
            """

            client = None
            try:
                from oic_all_dim import authentication_lock,credential_values,auth_event,publish_credentials,jwt_exp,auth_status
                with authentication_lock():
                    expected=credential_values()
                    client = OICClient(cookie=cookie,token="",timeout=45,retries=2)
                    token = client.request_token("AH")
                    if cookie==expected[0] and publish_credentials(expected,client.cookie_header(),token):
                        auth_event("IDLE",cookie_status="VALID",expires=jwt_exp(token),last_check=time.time(),last_refresh=time.time(),refresh_count=auth_status().get("refresh_count",0)+1)

                updated_cookie = (
                    client.cookie_header()
                )

                self.call_from_thread(
                    self.session_validation_finished,
                    sequence,
                    cookie,
                    token,
                    updated_cookie,
                    None,
                )

            except Exception as exc:
                self.call_from_thread(
                    self.session_validation_finished,
                    sequence,
                    cookie,
                    None,
                    None,
                    exc,
                )

            finally:
                if client is not None:
                    client.close()

        def session_validation_finished(
            self,
            sequence: int,
            original_cookie: str,
            token: str | None,
            updated_cookie: str | None,
            error,
        ) -> None:
            # Discard stale results if the user edited
            # the Cookie while the request was running.

            self.auth_check_running = False
            self.auth_operation = "IDLE"
            if sequence != self.auth_sequence:
                if self.cookie_value() and self.cookie_value()!=original_cookie and not self.busy:
                    self.schedule_auth_check(delay=0.3)
                elif self.cookie_state=="CHECKING":
                    self.cookie_state="NOT CHECKED"
                    self.cookie_message="Credential editor changed; automatic validation will retry"
                self.refresh_auth_cards()
                return

            if self.busy:
                return

            if (
                self.cookie_value()
                != original_cookie
            ):
                return

            self.cookie_checked_at = (
                datetime.now().strftime(
                    "%H:%M:%S"
                )
            )

            if error is not None:
                if isinstance(
                    error,
                    OICSessionExpired,
                ):
                    self.cookie_state = (
                        "SESSION_EXPIRED"
                    )

                elif isinstance(
                    error,
                    OICAuthenticationError,
                ):
                    self.cookie_state = "REJECTED"

                else:
                    self.cookie_state = "ERROR"

                self.auth_operation = "ERROR"
                message = str(error)

                self.cookie_message = message[:80]

                self.refresh_auth_cards()

                self.info(
                    "Session validation failed: "
                    + message,
                    "error",
                )

                # Keep session failures in the auth cards and log, not the operation monitor.

                # A confirmed expired session can use the existing browser login once.
                if isinstance(error,OICSessionExpired) and not getattr(self,"auto_start_attempted",False):
                    self.auto_start_attempted=True
                    self.action_auto_auth()
                return

            # Session is accepted by GenToken.

            self.auth_operation = "VALID"
            self.cookie_state = "VALID"
            self.cookie_message = "GenToken successful"

            self.active_token = token

            # Preserve all original Cookie values and
            # any updates returned by Set-Cookie.

            final_cookie = (
                updated_cookie
                or original_cookie
            )

            self.last_token_value = token
            self.last_cookie_value = final_cookie

            self.query_one(
                "#token",
                Input,
            ).value = token

            self.query_one(
                "#cookie",
                Input,
            ).value = final_cookie

            self.refresh_auth_cards()

            try:
                update_env({
                    "OIC_BEARER_TOKEN": token,
                    "OIC_COOKIE": final_cookie,
                    "OIC_OUTPUT_DIR": self.output_value(),
                })

                self.last_env_signature = (
                    env_signature()
                )

                self.dirty = False

                self.cookie_message = "GenToken successful / saved to .env"
                self.refresh_auth_cards()

            except OSError as exc:
                self.info(
                    "Session valid, but .env could not "
                    f"be updated: {exc}",
                    "warning",
                )

            # Authentication status remains in the existing validation cards.

        # ====================================================
        # BUTTON EVENTS
        # ====================================================

        def on_button_pressed(
            self,
            event: Button.Pressed,
        ) -> None:
            button_id = event.button.id

            if button_id == "settings":
                self.toggle_settings()

            elif button_id == "open_query_output":
                self.action_open_output(query=True)

            elif button_id == "reload":
                self.action_reload_config()

            elif button_id == "save":
                self.save_credentials()

            elif button_id in ("clear_token","clear_cookie"):
                if not self.busy and not self.catalog_running:
                    name=button_id.split("_",1)[1]
                    self.auth_sequence += 1
                    self.cancel_auth_timer()
                    self.query_one("#"+name,Input).value=""
                    if name=="token":
                        self.active_token=""
                    self.dirty=True
                    self.refresh_auth_cards()

            elif button_id in ("show_token","show_cookie"):
                field=self.query_one("#"+button_id.split("_",1)[1],Input)
                field.password=not field.password
                event.button.label="SHOW" if field.password else "HIDE"
            elif button_id=="auto_auth":
                self.action_auto_auth()
            elif button_id=="run_queries":
                if not self.busy and not self.catalog_running and not self.auth_check_running:
                    self.start_selected_query()
            elif button_id=="job_plan":
                self.action_prepare_pending_jobs()
            elif button_id=="load_all":
                self.start_catalog_workflow("all")

            elif button_id == "start":
                self.action_start_collection()

            elif button_id == "stop":
                self.action_stop_collection()
            elif button_id == "force_stop":
                self.force_stop_collection()
            elif button_id in ("edit_selected","remove_selected","move_selected_up","move_selected_down"):
                self.manage_selected_item({"edit_selected":"edit","remove_selected":"remove",
                    "move_selected_up":"up","move_selected_down":"down"}[button_id])

            elif button_id == "open":
                self.action_open_output()

            elif button_id == "resume_run":
                self.resume_selected_item()
            elif button_id == "open_job_designer":
                self.open_job_designer()
            elif button_id == "export_catalog":
                self.action_export_catalog()
            elif button_id == "open_designer":
                self.open_query_designer()
            elif button_id == "prepare_all_dimensions":
                self.action_prepare_all_dimensions()
            elif button_id == "refresh_all_catalogs":
                self.start_catalog_workflow("catalog")
            elif button_id == "export_verified_catalog":
                self.start_catalog_workflow("verify")

        # ====================================================
        # SELECTED INSURANCE CLASSES
        # ====================================================

        def selected_codes(self) -> list[str]:
            return [self.selected_code]

        # ====================================================
        # COLLECTION ACTIONS
        # ====================================================

        def action_test_api(self) -> None:
            self.start_job(
                mode="test"
            )


        def watch_collection_schedule(self):

            """Daily STOP and RESUME using existing operation handlers."""

            if not self.schedule_armed:
                return

            from datetime import datetime

            from oic_all_dim import (
                schedule_available,
                next_schedule_start,
                THAILAND_TZ,
            )

            # ------------------------------------------------
            # OUTSIDE COLLECTION WINDOW
            # ------------------------------------------------

            if not schedule_available("collection"):

                if not self.schedule_paused:

                    self.schedule_paused = True

                    if (
                        self.collect_all_active
                        and self.catalog_running
                    ):

                        self.schedule_retry_phase = (
                            "verify"
                            if "verify" in self.collect_all_attempted
                            else "catalog"
                        )

                    elif (
                        self.collect_all_active
                        and self.prepare_running
                    ):

                        self.schedule_retry_phase = "members"

                    # Identical STOP operation to the STOP button.
                    # Only automatic continuation is preserved.

                    self.action_stop_collection(
                        scheduled=True
                    )

                if (
                    not self.busy
                    and not self.catalog_running
                    and not self.prepare_running
                    and self.active_run is None
                ):

                    opening = datetime.fromtimestamp(
                        next_schedule_start("collection"),
                        THAILAND_TZ,
                    ).strftime("%Y-%m-%d %H:%M")

                    self.query_one(
                        "#status",
                        Static,
                    ).update(
                        f"WAITING SCHEDULE / "
                        f"Next collection {opening} ICT"
                    )

                    self.query_one(
                        "#stop",
                        Button,
                    ).disabled = False

                return

            # ------------------------------------------------
            # WAIT UNTIL PREVIOUS OPERATION HAS FINISHED
            # ------------------------------------------------

            if (
                self.busy
                or self.catalog_running
                or self.prepare_running
                or self.auth_check_running
                or self.active_run is not None
            ):
                return

            # ------------------------------------------------
            # RESUME EXISTING OPERATION
            # ------------------------------------------------

            if self.schedule_paused:

                self.schedule_paused = False

                self.stop_event.clear()

                self.collect_all_active = True

                # Re-evaluate persisted preparation checkpoints.
                # Do not create a new job or preparation ID.

                self.collect_all_attempted.clear()

                self.info(
                    "SCHEDULE | RESUMING EXISTING OPERATION",
                    "success",
                )

            if self.collect_all_active:

                self.query_one(
                    "#stop",
                    Button,
                ).disabled = False

                self.advance_collect_all()

        def advance_collect_all(self):

            """
            Continue the selected START ALL operation using
            existing catalog, verification, member and job plans.

            Recovery uses existing persisted data.
            No new collection or checkpoint engine.
            """

            if not self.collect_all_active:
                return

            try:

                from oic_all_dim import (
                    OICDatabase,
                    DB_PATH,
                    execution_plan_matches,
                    schedule_available,
                    auth_status,
                    credential_values,
                    jwt_exp,
                    THAILAND_TZ,
                    TOKEN_REFRESH_MARGIN,
                )

                from oic_all_dim_prepare import (
                    compatible_inventory,
                    selected_cubes,
                    normalize_settings,
                    load_all_catalogs,
                )

                from oic_query import (
                    load_verification_report,
                    load_bundled_catalog,
                )

                # ============================================
                # SCHEDULE AND AUTHENTICATION
                # ============================================

                if self.schedule_armed:

                    if not schedule_available(
                        "collection"
                    ):
                        return

                    status = auth_status()

                    cookie, token = credential_values()

                    login = float(
                        status.get("last_login") or 0
                    )

                    expiry = jwt_exp(token)

                    now = time.time()

                    if (
                        not cookie
                        or not token
                        or login <= 0
                        or datetime.fromtimestamp(
                            login,
                            THAILAND_TZ,
                        ).date()
                        != datetime.fromtimestamp(
                            now,
                            THAILAND_TZ,
                        ).date()
                        or not schedule_available(
                            "auth",
                            at=login,
                        )
                        or expiry <= now + TOKEN_REFRESH_MARGIN
                        or status.get("cookie_status") != "VALID"
                        or status.get("expires") != expiry
                        or status.get("state") != "IDLE"
                    ):

                        self.query_one(
                            "#status",
                            Static,
                        ).update(
                            "WAITING AUTH / "
                            "Waiting for today's validated Cookie and JWT"
                        )

                        return

                # ============================================
                # EXISTING OPERATION GUARDS
                # ============================================

                if self.stop_event.is_set():
                    return

                if (
                    self.active_run is not None
                    or self.busy
                    or self.catalog_running
                    or self.prepare_running
                    or self.auth_check_running
                ):
                    return

                self.sync_runtime_credentials()

                selection = self.collect_all_selection

                if not selection:

                    raise RuntimeError(
                        "START ALL selection missing"
                    )

                mode = selection["mode"]

                prep_id = selection.get(
                    "prep_id"
                )

                # Reload persisted catalog and verification data.
                # Required after an interrupted preparation.

                catalogs = load_all_catalogs()

                self.catalog_snapshot = catalogs

                self.field_catalog = catalogs["MV/FY"][1]

                db = (
                    OICDatabase(DB_PATH)
                    if DB_PATH.is_file()
                    else None
                )

                try:

                    # ========================================
                    # RECOVER THE SAME START ALL JOB
                    # ========================================

                    if mode == "new" and db:

                        existing = latest_full_collection(
                            db,
                            catalogs,
                            job_id=selection["job_id"],
                        )

                        if existing:

                            mode = "resume"

                            prep_id = existing["id"]

                            self.collect_all_selection = {
                                "mode": "resume",
                                "prep_id": prep_id,
                            }

                    prior = (
                        db.get_preparation(prep_id)
                        if db and prep_id
                        else None
                    )

                    # ========================================
                    # RESUME EXISTING COLLECTION PLAN
                    # ========================================

                    if mode == "resume":

                        if not prior:

                            raise RuntimeError(
                                "Saved preparation missing; "
                                "use START NEW"
                            )

                        summary = json.loads(
                            prior["summary_json"]
                        )

                        if prior["status"] == "READY":

                            if not execution_plan_matches(
                                db,
                                prior,
                                catalogs,
                            ):

                                raise RuntimeError(
                                    "Saved plan no longer compatible; "
                                    "use Main Collector"
                                )

                            settings = normalize_settings(
                                summary["plan_settings"]
                            )

                            scope = [
                                key
                                for key, (profile, _, _)
                                in catalogs.items()
                                if profile["availability"]
                                != "NOT_AVAILABLE"
                            ]

                            if not settings.get("scope"):

                                settings["scope"] = [
                                    key
                                    for key in catalogs
                                    if db.conn.execute(
                                        """
                                        SELECT 1
                                        FROM oic_jobs
                                        WHERE prep = ?
                                        AND cube = ?
                                        LIMIT 1
                                        """,
                                        (
                                            prep_id,
                                            key,
                                        ),
                                    ).fetchone()
                                ]

                            if set(settings["scope"]) != set(scope):

                                raise RuntimeError(
                                    "Saved plan is not full scope"
                                )

                            auto_plan = {
                                "job_id": (
                                    summary.get("job_id")
                                    or "ALL"
                                ),
                                "preparation_id": prep_id,
                                "config": settings,
                                "create": False,
                            }

                            self.action_start_collection(
                                auto_plan=auto_plan
                            )

                            return

                        # ------------------------------------
                        # INTERRUPTED JOB PLAN
                        # ------------------------------------

                        if (
                            prior["status"] != "PREPARING"
                            or not str(
                                summary.get("job_id") or ""
                            ).startswith("ALL-")
                        ):

                            raise RuntimeError(
                                "Saved plan is not ready; "
                                "use Main Collector"
                            )

                        settings = normalize_settings(
                            summary["plan_settings"]
                        )

                        auto_plan = {
                            "job_id": summary["job_id"],
                            "preparation_id": prep_id,
                            "config": settings,
                            "create": True,
                        }

                    # ========================================
                    # NEW OR INTERRUPTED PREPARATION
                    # ========================================

                    elif mode == "new":

                        settings = normalize_settings(
                            selection["config"]
                        )

                        settings.pop("scope", None)

                        auto_plan = {
                            "job_id": selection["job_id"],
                            "preparation_id": None,
                            "config": settings,
                            "create": True,
                        }

                    else:

                        raise RuntimeError(
                            "Invalid START ALL mode"
                        )

                    # ========================================
                    # PHASE 1 / CATALOG DISCOVERY
                    # ========================================

                    available = {
                        key: value
                        for key, value in catalogs.items()
                        if value[0]["availability"]
                        != "NOT_AVAILABLE"
                    }

                    if not available:

                        raise RuntimeError(
                            "No available collection scope"
                        )

                    ready = {
                        key
                        for key, (
                            profile,
                            catalog,
                            fields,
                        ) in available.items()
                        if (
                            profile["availability"] == "AVAILABLE"
                            and catalog.get("web_scope_ready")
                            and fields
                        )
                    }

                    if ready != set(available):

                        phase = "catalog"

                    else:

                        # ====================================
                        # PHASE 2 / FIELD VERIFICATION
                        # ====================================

                        verified = set()

                        for key, (_, _, fields) in available.items():

                            code, kind = key.split("/")

                            report = load_verification_report(
                                code,
                                kind,
                            )

                            bundle = (
                                load_bundled_catalog(
                                    code,
                                    kind,
                                )
                                or {}
                            )

                            if report is not None:

                                # A partial verification report
                                # is not a completed verification.

                                if not report.get(
                                    "completed_at"
                                ):

                                    continue

                                verified.add(key)

                            elif any(
                                (
                                    bundle.get(
                                        "verification_report_counts"
                                    )
                                    or {}
                                ).values()
                            ):

                                verified.add(key)

                        if verified != set(available):

                            phase = "verify"

                        else:

                            # ================================
                            # PHASE 3 / MEMBER INVENTORY
                            # ================================

                            selected = selected_cubes(
                                catalogs,
                                settings,
                            )

                            if set(selected) != set(available):

                                raise RuntimeError(
                                    "Saved plan does not cover "
                                    "all available cubes"
                                )

                            settings["scope"] = list(
                                selected
                            )

                            try:

                                if not db:

                                    raise ValueError(
                                        "No saved member inventory"
                                    )

                                compatible_inventory(
                                    db.conn,
                                    selected,
                                )

                            except ValueError:

                                # Existing member discovery engine
                                # restores its SQLite checkpoints.

                                phase = "members"

                            else:

                                # ============================
                                # PHASE 4 / JOB PLAN
                                # PHASE 5 / COLLECTION
                                # ============================

                                self.action_start_collection(
                                    auto_plan=auto_plan
                                )

                                return

                finally:

                    if db:

                        db.close()

                # ============================================
                # CONTINUE THE REQUIRED PREPARATION PHASE
                # ============================================

                if phase in self.collect_all_attempted:

                    raise RuntimeError(
                        f"{phase.upper()} still incomplete; "
                        "update in Main Collector"
                    )

                # Check again before launching the next phase.

                if (
                    self.schedule_armed
                    and not schedule_available("collection")
                ):
                    return

                self.collect_all_attempted.add(
                    phase
                )

                self.schedule_retry_phase = None

                self.info(
                    f"START ALL | CONTINUING {phase.upper()}"
                )

                if phase == "members":

                    self.action_prepare_all_dimensions()

                else:

                    # Existing catalog worker.
                    # Existing verification checkpoint recovery.
                    #
                    # Catalog discovery may refresh saved cubes.
                    # Verification reuses previously verified fields.
                    # Member discovery resumes persisted inventory.

                    self.start_catalog_workflow(
                        phase
                    )

                if not self.busy:

                    raise RuntimeError(
                        f"Could not start {phase.upper()}; "
                        "use Main Collector"
                    )

            except Exception as exc:

                self.collect_all_active = False

                self.schedule_armed = False

                self.schedule_paused = False

                self.query_one(
                    "#stop",
                    Button,
                ).disabled = (
                    not self.busy
                    and self.active_run is None
                )

                self.info(
                    f"START ALL | {exc}",
                    "error",
                )

                self.query_one(
                    "#status",
                    Static,
                ).update(
                    "START ALL / INCOMPLETE"
                )

            # Source-compatible replacement for PR #33.
            # No new dependencies or database schema changes.
            # Windows shutdown and live OIC execution not tested.

        def action_start_collection(self,jid=None,auto_plan=None) -> None:
            if self.busy or self.catalog_running or self.auth_check_running or self.active_run is not None:
                return
            from oic_all_dim import schedule_available
            if not schedule_available("collection"):
                if auto_plan is None:
                    self.info("Collection window closed / WAITING SCHEDULE", "warning")
                return
            try:
                if auto_plan is not None:
                    jobs = [auto_plan]
                    self.sync_runtime_credentials()
                else:
                    entries=read_applied_jobs()["jobs"]
                    jobs=[j for j in entries if j["status"]=="READY" and (jid is None or j["job_id"]==jid)]
                    if jid is None and any(j["status"]=="PENDING" for j in entries):
                        self.info("Pending jobs are excluded until JOB PLAN is complete.","warning")
                    if not jobs:
                        self.info("No ready jobs; APPLY and JOB PLAN first.","warning")
                        return
                    self.save_credentials()
            except Exception as exc:
                self.info(str(exc),"error")
                return
            self.cancel_auth_timer()
            self.stop_event.clear()
            self.set_busy(True)
            self.query_one("#status",Static).update("COLLECTING / Starting workers")
            self.query_one("#progress",ProgressBar).update(total=100,progress=0)
            self.all_collection_snapshot=None
            self.query_one("#collection_metrics",Static).update("WORKER SLOTS — | SPEED — | ETA —")
            self.all_collection_worker(jobs,self.catalog_snapshot,auto_plan=auto_plan)

        @work(thread=True,group="all-collection",exclusive=True)
        def all_collection_worker(self,jobs,catalogs,auto_plan=None):
            outcomes=[]
            error=None
            jid=None
            try:
                from oic_all_dim import supervisor_lock,OICDatabase,DB_PATH,recover_old_runs,run_extraction
                from oic_all_dim_prepare import normalize_settings
                with supervisor_lock():
                    db=OICDatabase(DB_PATH)
                    try:
                        db.initialize_schema()
                        recover_old_runs(db)
                        if auto_plan is None:
                            latest={j["job_id"]:j for j in read_applied_jobs()["jobs"]}
                            if any(latest.get(job["job_id"])!=job for job in jobs):
                                raise RuntimeError("Job queue changed; start again")
                        elif auto_plan["create"]:
                            from oic_all_dim import run_prepare
                            jid = auto_plan["job_id"]
                            summary = {}
                            self.call_from_thread(self.job_operation_started,jid,"PREPARING")
                            def progress(event, **data):
                                if event == "summary":
                                    summary.update(data["summary"])
                                prep_id = (data.get("preparation_id") if event == "preparation_created"
                                           else summary.get("preparation") if event == "summary" else None)
                                if prep_id:
                                    self.call_from_thread(setattr, self, "collect_all_selection",
                                                          {"mode": "resume", "prep_id": prep_id})
                                self.call_from_thread(self.prepare_progress,event,data)
                            result = run_prepare(db,catalogs=catalogs,on_progress=progress,
                                stop_event=self.stop_event,mode="plan",settings=auto_plan["config"],
                                job_id=jid,prep_id=auto_plan["preparation_id"])
                            if result == 130 or self.stop_event.is_set():
                                return
                            if result or not summary.get("preparation"):
                                raise RuntimeError("START ALL plan incomplete")
                            jobs = [dict(auto_plan,preparation_id=summary["preparation"])]
                        for index,job in enumerate(jobs,1):
                            if self.stop_event.is_set():
                                break
                            jid=job["job_id"]
                            prep=job["preparation_id"]
                            saved=db.get_preparation(prep)
                            if not saved or saved["status"]!="READY":
                                raise RuntimeError(f"{jid}: JOB PLAN REQUIRED")
                            stored=normalize_settings(json.loads(saved["summary_json"])["plan_settings"])
                            if not stored.get("scope"):
                                stored["scope"]=[k for k in catalogs if db.conn.execute(
                                    "SELECT 1 FROM oic_jobs WHERE prep=? AND cube=? LIMIT 1",(prep,k)).fetchone()]
                            if stored!=job["config"]:
                                raise RuntimeError(f"{jid}: configuration differs from saved plan; JOB PLAN REQUIRED")
                            self.call_from_thread(self.job_operation_started,jid,f"START COLLECTION {index}/{len(jobs)}")
                            previous=db.conn.execute("SELECT id FROM oic_runs WHERE prep=? ORDER BY created_at DESC LIMIT 1",(prep,)).fetchone()
                            result=run_extraction(db,prep_id=prep,catalogs=catalogs,stop_event=self.stop_event,
                                on_progress=lambda snapshot:self.call_from_thread(self.all_collection_progress,snapshot))
                            active=bool(db.active_runs())
                            summary=json.loads(db.get_preparation(prep)["summary_json"])
                            export=summary.get("excel_export",{})
                            last=db.conn.execute("SELECT id,state FROM oic_runs WHERE prep=? ORDER BY created_at DESC LIMIT 1",(prep,)).fetchone()
                            external_stop=last and (not previous or last["id"]!=previous["id"]) and last["state"]=="STOPPED"
                            state="STOPPING" if active else "STOPPED" if self.stop_event.is_set() or external_stop or result==130 else "PARTIAL" if result else "COMPLETED"
                            outcomes.append((jid,state,export.get("status","-")))
                            jid=None
                            if state!="COMPLETED":
                                break
                    finally:
                        db.close()
            except Exception as exc:
                error=str(exc)
                if jid:
                    outcomes.append((jid,"ERROR","-"))
            finally:
                self.call_from_thread(self.all_collection_finished,outcomes,len(jobs),error)

        def all_collection_progress(self,snapshot):
            if not snapshot:
                return
            self.all_collection_snapshot=snapshot
            run=snapshot["run"]
            t=snapshot["totals"]
            self.query_one("#progress",ProgressBar).update(total=max(1,t["planned"]),progress=t["covered"])
            state="STOPPING" if self.stop_event.is_set() or run["stop"] else "RUNNING" if run["barrier"] else "STARTING"
            if run["state"]!="RUNNING":
                state=run["state"]
            elif state=="RUNNING" and snapshot.get("auth",{}).get("state") in ("REFRESHING","RELOGIN_RUNNING","AUTH_VALIDATING","AUTH_RETRY_WAIT","WAITING_AUTH","AUTH_RECOVERED"):
                state=snapshot["auth"]["state"]
            export=t.get("excel_export",{})
            if export.get("status")=="EXPORTING":
                state="EXPORTING"
            elapsed=max(0,time.time()-run["created_at"])
            speed=t.get("run_cells",0)/elapsed if elapsed>0 else 0
            remaining=max(0,t["planned"]-t["covered"])
            eta=(f"{int(remaining/speed)//3600}h {int(remaining/speed)%3600//60:02d}m") if speed>0 and remaining and state=="RUNNING" else "—"
            self.query_one("#collection_metrics",Static).update(
                f"WORKER SLOTS {t['running']}/{run['workers']} | RUN AVG {speed:,.1f} cells/s | ETA (run avg) {eta}")
            self.query_one("#status",Static).update(
                f"{self.active_job_id or '-'} / COLLECTION / {state} / Jobs {t['jobs_done']}/{t['jobs']} / "
                f"Cells {t['covered']:,}/{t['planned']:,} / "
                f"Running {t['running']} / Failed {t['failed']} / Splits {t['splits']} / "
                + ("Excel deferred" if export.get("status")=="DEFERRED" else
                   f"Excel {export.get('status','-')} / {export.get('rows',0):,} rows / {export.get('files',0)} files"))

        def all_collection_finished(self,outcomes,total,error):
            self.collect_all_active=False
            self.active_job_id=None
            self.set_busy(False)
            self.query_one("#collection_metrics",Static).update("WORKER SLOTS — | SPEED — | ETA —")
            self.poll_jobs(force=True)
            self.watch_env_file()
            self.reload_member_summary()
            completed=sum(state=="COMPLETED" for _,state,_ in outcomes)
            status="ERROR" if error else "STOPPED" if self.stop_event.is_set() or any(state=="STOPPED" for _,state,_ in outcomes) else "COMPLETED" if completed==total else "INCOMPLETE"
            detail=f"COLLECTION {status} / {completed}/{total} completed / {total-len(outcomes)} not started"
            for jid,state,export in outcomes:
                self.info(f"{jid} / {state} / Excel {export}","success" if state=="COMPLETED" else "warning")
            if completed==total:
                self.query_one("#progress",ProgressBar).update(total=1,progress=1)
            self.query_one("#status",Static).update(detail)
            self.info(detail+(" / "+error if error else ""),"error" if error else "info")
            if self.schedule_armed:
                from oic_all_dim import schedule_available
                if (not error and completed != total and
                        (self.schedule_paused or
                         (status == "STOPPED" and not schedule_available("collection")))):
                    self.schedule_paused = True
                    self.watch_collection_schedule()
                else:
                    # Completion, a manual stop or a real error must not spin.
                    self.schedule_armed = False
                    self.schedule_paused = False
                    self.query_one("#stop", Button).disabled = not self.busy and self.active_run is None

        def action_stop_collection(self, scheduled=False) -> None:
            if not scheduled:
                self.schedule_armed = False
                self.schedule_paused = False
                self.schedule_retry_phase = None
            self.collect_all_active=False
            if self.active_run is not None:
                (self.active_run / "stop.flag").touch()
                self.info("STOPPING / No new queries or tasks; workers finish active requests.", "warning")
                self.query_one("#status", Static).update("STOPPING / Waiting for workers")
                return
            if not self.busy:
                if not scheduled:
                    self.query_one("#stop", Button).disabled = True
                    self.query_one("#status", Static).update("STOPPED")
                return

            self.stop_event.set()

            self.info(
                "Stop requested. "
                "Waiting for the current request...",
                "warning",
            )

            self.query_one(
                "#status",
                Static,
            ).update(
                "STOP REQUESTED / "
                "Finishing current operation"
            )

        def force_stop_collection(self) -> None:
            if self.active_run is None:
                return
            if time.monotonic() > self.force_confirm_until:
                self.force_confirm_until = time.monotonic() + 8
                self.info("FORCE STOP will terminate active workers. Press again within 8 seconds to confirm.", "warning")
                return
            (self.active_run / "stop.flag").touch()
            (self.active_run / "force_stop.flag").touch()
            self.force_confirm_until = 0
            self.info("FORCE STOP requested; completed chunks remain saved.", "warning")

        # ====================================================
        # OPEN OUTPUT DIRECTORY
        # ====================================================

        def action_open_output(self,query=False) -> None:
            output_dir = resolve_output_path(self.output_value()).resolve() if query else BASE_DIR / "output"

            try:
                output_dir.mkdir(
                    parents=True,
                    exist_ok=True,
                )

                if sys.platform == "win32":
                    os.startfile(
                        str(output_dir)
                    )

                else:
                    import subprocess

                    subprocess.Popen(
                        (
                            ["open", str(output_dir)]
                            if sys.platform == "darwin"
                            else ["xdg-open", str(output_dir)]
                        )
                    )

                self.info(
                    f"Opened output: {output_dir}",
                    "success",
                )

            except Exception as exc:
                self.info(
                    f"Cannot open output: {exc}",
                    "error",
                )

        # ====================================================
        # BUSY STATE
        # ====================================================

        def set_busy(
            self,
            busy: bool,
        ) -> None:
            self.busy = busy
            self.query_one("#progress_panel",Vertical).set_class(not (busy or self.active_run is not None),"operation_idle")
            if busy:
                self.mask_credentials()
            self.query_one("#force_stop",Button).display=self.active_run is not None
            self.query_one("#force_stop",Button).disabled=self.active_run is None
            self.query_one("#cube_select",Select).disabled=busy

            for button_id in (
                "reload",
                "save",
                "load_all",
                "job_plan",
                "run_queries",
                "clear_token",
                "clear_cookie",
                "show_token",
                "show_cookie",
                "start",
                "prepare_all_dimensions",
                "refresh_all_catalogs",
                "export_verified_catalog",
                "open_designer",
                "open_job_designer", "export_catalog", "edit_selected", "remove_selected",
                "move_selected_up", "move_selected_down",
                "auto_auth",
                "resume_run",
            ):
                self.query_one(
                    f"#{button_id}",
                    Button,
                ).disabled = busy

            for input_id in (
                "token",
                "cookie",
                "output",
            ):
                self.query_one(
                    f"#{input_id}",
                    Input,
                ).disabled = busy

            for code in PROFILES:
                self.query_one(
                    f"#code_{code}",
                    Checkbox,
                ).disabled = busy

            self.query_one(
                "#stop",
                Button,
            ).disabled = not busy and self.active_run is None
            self.refresh_selection_actions()

        # ====================================================
        # DATA TABLE
        # ====================================================

        def update_row(
            self,
            code: str,
            state: str,
            count: int = 0,
            size: int = 0,
        ) -> None:
            table = self.query_one(
                "#table",
                DataTable,
            )

            colors = {
                "READY": "#9aafbd",
                "RUNNING": "#dfbf86",
                "SUCCESS": "#79c7aa",
                "FAILED": "#ed9898",
                "STOPPED": "#dfbf86",
            }

            self.state_by_code[code] = state

            if state == "SUCCESS":
                self.rows_by_code[code] = count

            elif state == "FAILED":
                self.rows_by_code[code] = 0

            table.update_cell(
                code,
                "rows",
                (
                    f"{count:,}"
                    if count
                    else "—"
                ),
            )

            table.update_cell(
                code,
                "size",
                (
                    f"{size:,} B"
                    if size
                    else "—"
                ),
            )

            table.update_cell(
                code,
                "state",
                Text(
                    state,
                    style=colors.get(
                        state,
                        "#a9bbc7",
                    ),
                ),
            )

            self.update_summary()

        # ====================================================
        # SUMMARY
        # ====================================================

        def update_summary(self) -> None:
            total_rows = sum(
                self.rows_by_code.values()
            )

            success_count = sum(
                1
                for state in self.state_by_code.values()
                if state == "SUCCESS"
            )

            failed_count = sum(
                1
                for state in self.state_by_code.values()
                if state == "FAILED"
            )

            running_count = sum(
                1
                for state in self.state_by_code.values()
                if state == "RUNNING"
            )

            summary = (
                f"AVAILABLE  {len(PROFILES)}"
                "       "
                f"SUCCESS  {success_count}"
                "       "
                f"RUNNING  {running_count}"
                "       "
                f"FAILED  {failed_count}"
                "       "
                f"RECORDS  {total_rows:,}"
            )

            self.query_one(
                "#summary",
                Static,
            ).update(summary)

        # ====================================================
        # PROGRESS
        # ====================================================

        def set_progress(
            self,
            current: int,
            total: int,
        ) -> None:
            self.query_one(
                "#progress",
                ProgressBar,
            ).update(
                total=max(total, 1),
                progress=current,
            )

            self.query_one(
                "#status",
                Static,
            ).update(
                "COLLECTING / "
                f"{current} of {total} categories"
            )

        # ====================================================
        # START COLLECTION
        # ====================================================

        def start_job(
            self,
            mode: str,
        ) -> None:
            if self.busy or self.catalog_running or self.auth_check_running or self.active_run is not None or self.query_one("#export_verified_catalog", Button).disabled:
                return

            codes = self.selected_codes()

            if not codes:
                self.info(
                    "Select at least one category.",
                    "warning",
                )
                return

            cookie = self.cookie_value()
            token = self.token_value()

            if not cookie:
                self.cookie_state = "MISSING"
                self.cookie_message = (
                    "Enter OIC_COOKIE"
                )

                self.refresh_auth_cards()

                self.info(
                    "OIC_COOKIE is missing. "
                    "Enter a valid session Cookie.",
                    "error",
                )

                return

            if mode == "test":
                codes = codes[:1]

            output_dir = resolve_output_path(
                self.output_value()
            )

            # Cancel pending Cookie validation.
            # Collection will request GenToken itself.

            self.cancel_auth_timer()
            self.auth_sequence += 1

            self.stop_event.clear()

            self.rows_by_code = {
                code: 0
                for code in PROFILES
            }

            self.state_by_code = {
                code: "READY"
                for code in PROFILES
            }

            self.failed_count = 0

            for code in PROFILES:
                self.update_row(
                    code,
                    "READY",
                )

            self.set_busy(True)

            self.query_one(
                "#progress",
                ProgressBar,
            ).update(
                total=max(len(codes), 1),
                progress=0,
            )

            self.query_one(
                "#status",
                Static,
            ).update(
                f"{mode.upper()} / "
                f"{', '.join(codes)}"
            )

            self.info(
                f"Starting {mode.upper()} / "
                f"{', '.join(codes)}"
            )

            self.collection_worker(
                mode,
                codes,
                cookie,
                token,
                output_dir,
            )

        # ====================================================
        # AUTH REFRESHED DURING COLLECTION
        # ====================================================

        def collection_auth_updated(
            self,
            token: str,
            cookie: str,
            persist: bool = True,
        ) -> None:
            renewed = token != self.last_token_value
            self.auth_operation = "VALID"
            self.cookie_state = "VALID"
            self.cookie_message = "GenToken successful" if renewed else "Cookie updated by server"
            if renewed or persist:
                self.cookie_checked_at = datetime.now().strftime("%H:%M:%S")

            self.active_token = token

            self.last_token_value = token
            self.last_cookie_value = cookie

            self.query_one(
                "#token",
                Input,
            ).value = token

            self.query_one(
                "#cookie",
                Input,
            ).value = cookie

            self.refresh_auth_cards()

            if not persist:
                self.last_env_signature = env_signature()
                self.dirty = False
                return
            try:
                update_env({
                    "OIC_BEARER_TOKEN": token,
                    "OIC_COOKIE": cookie,
                    "OIC_OUTPUT_DIR": self.output_value(),
                })

                self.last_env_signature = (
                    env_signature()
                )

                self.dirty = False

                self.info(
                    "Authentication refreshed / "
                    "credentials saved to .env",
                    "success",
                )

            except OSError as exc:
                self.info(
                    f"Could not save refreshed JWT: {exc}",
                    "warning",
                )

        # ====================================================
        # COLLECTION FINISHED
        # ====================================================

        def collection_finished(
            self,
            mode: str,
            result=None,
            error=None,
            stopped: bool = False,
        ) -> None:
            self.set_busy(False)

            if stopped:
                for code, state in list(
                    self.state_by_code.items()
                ):
                    if state == "RUNNING":
                        self.update_row(
                            code,
                            "STOPPED",
                        )

                self.query_one(
                    "#status",
                    Static,
                ).update(
                    "STOPPED / Operation interrupted"
                )

                self.info(
                    "Collection stopped. "
                    "No incomplete Excel file retained.",
                    "warning",
                )

                return

            if error is not None:
                message = str(error)

                if isinstance(
                    error,
                    OICSessionExpired,
                ):
                    self.cookie_state = (
                        "SESSION_EXPIRED"
                    )

                    self.cookie_message = message

                elif isinstance(
                    error,
                    OICAuthenticationError,
                ):
                    self.cookie_state = "REJECTED"
                    self.cookie_message = message

                for code, state in list(
                    self.state_by_code.items()
                ):
                    if state == "RUNNING":
                        self.update_row(
                            code,
                            "FAILED",
                        )

                self.refresh_auth_cards()

                self.query_one(
                    "#status",
                    Static,
                ).update(
                    "FAILED / " + message[:120]
                )

                self.info(
                    f"{mode.upper()} failed: {message}",
                    "error",
                )

                self.info(
                    "Terminal UI remains active. "
                    "Edit Cookie and retry.",
                    "warning",
                )

                # Do not close or exit the application.
                return

            self.last_output = (
                result.get("output")
                if result
                else None
            )

            if mode == "test":
                message = (
                    "TEST PASSED / "
                    f"{result['rows']:,} rows / "
                    "No Excel created"
                )

            else:
                message = (
                    "COMPLETE / "
                    f"{result['rows']:,} rows / "
                    f"{len(result['errors'])} failed"
                )

            self.query_one(
                "#status",
                Static,
            ).update(message)

            self.info(
                message,
                (
                    "success"
                    if not result["errors"]
                    else "warning"
                ),
            )

            if result and result.get("output"):
                output_path = result["output"]

                file_size = (
                    output_path.stat().st_size
                    / 1024
                    / 1024
                )

                self.info(
                    "Excel created: "
                    f"{output_path.name} "
                    f"({file_size:.2f} MB)",
                    "success",
                )

                self.info(
                    f"Output: {output_path}"
                )

            self.update_summary()

        # ====================================================
        # COLLECTION WORKER
        # ====================================================

        @work(
            thread=True,
            group="collection",
            exclusive=True,
        )
        def collection_worker(
            self,
            mode: str,
            codes: list[str],
            cookie: str,
            token: str,
            output_dir: Path,
        ) -> None:

            def log_callback(
                message: str,
                level: str = "info",
            ) -> None:
                self.call_from_thread(
                    self.info,
                    message,
                    level,
                )

            def auth_callback(
                new_token: str,
                new_cookie: str,
            ) -> None:
                self.call_from_thread(
                    self.collection_auth_updated,
                    new_token,
                    new_cookie,
                )

            def result_callback(
                code: str,
                state: str,
                count: int,
                size: int,
            ) -> None:
                self.call_from_thread(
                    self.update_row,
                    code,
                    state,
                    count,
                    size,
                )

            def progress_callback(
                current: int,
                total: int,
            ) -> None:
                self.call_from_thread(
                    self.set_progress,
                    current,
                    total,
                )

            try:
                result = collect(
                    codes=codes,
                    cookie=cookie,
                    token=token,
                    output_dir=output_dir,
                    timeout=args.timeout,
                    retries=args.retries,
                    test_only=(
                        mode == "test"
                    ),
                    stop_event=self.stop_event,
                    on_log=log_callback,
                    on_auth=auth_callback,
                    on_result=result_callback,
                    on_progress=progress_callback,
                )

                self.call_from_thread(
                    self.collection_finished,
                    mode,
                    result,
                )

            except OICStopped:
                self.call_from_thread(
                    self.collection_finished,
                    mode,
                    None,
                    None,
                    True,
                )

            except Exception as exc:
                self.call_from_thread(
                    self.collection_finished,
                    mode,
                    None,
                    exc,
                )

        # ====================================================
        # MAIN WINDOW: CONFIG BRIDGE AND CATALOG DISCOVERY
        # ====================================================

        def job_label(self,job):
            c=job["config"]
            keys=c.get("scope") or []
            scope="ALL" if not keys or len(keys)==15 else ",".join(keys)
            if job["status"]=="READY":
                state=self.job_states.get(job["job_id"],"READY")
            else:
                state="PREPARING" if self.active_job_id==job["job_id"] else "ERROR" if job.get("error") else "REPLAN REQUIRED" if job.get("preparation_id") else "NOT PREPARED"
            return f"{job['job_id']} {scope} | W:{c['workers']} X:{c['members_per_request']} Y:{c['years_per_request']} | {state}"

        def adopt_legacy_plan(self):
            if JOB_LIST_PATH.exists():
                return
            try:
                from oic_all_dim import supervisor_lock
                with supervisor_lock(), applied_list_write_lock(JOB_LIST_PATH):
                    if JOB_LIST_PATH.exists():
                        return
                    data=read_applied_jobs()
                    candidates=legacy_plan_candidates(self.catalog_snapshot,data["jobs"])
                    if len(candidates)!=1:
                        if candidates:
                            self.info("Multiple legacy plans found; open JOB DESIGNER and ADOPT PLAN.","warning")
                        return
                    prep,settings,original_id=candidates[0]
                    jid=adopt_job_reference(data,prep,settings,original_id)
                    save_applied_jobs(JOB_LIST_PATH,data)
                self.info(f"Existing plan adopted as {jid} | {prep[:12]} | original checkpoints retained","success")
            except Exception as exc:
                self.info(f"Existing plan not adopted: {exc}","warning")

        def poll_jobs(self,force=False):
            try:
                data=read_applied_jobs()
                changed=data["revision"]!=self.job_revision
                now=time.monotonic()
                if not force and not changed and now-getattr(self,"_job_status_poll",0)<4:
                    return
                states=job_statuses(data["jobs"])
                refresh=force or changed or states!=self.job_states
                self.applied_jobs=data["jobs"]
                self.job_states=states
                self.job_revision=data["revision"]
                self._job_status_poll=now
                if refresh:
                    self.update_query_summary()
                    self.update_pending_job_summary()
                self._job_last_error=None
            except Exception as exc:
                message=str(exc)
                if getattr(self,"_job_last_error",None)!=message:
                    self.info(f"Job list: {message}","warning")
                self._job_last_error=message

        def mask_credentials(self):
            for name in ("token","cookie"):
                self.query_one("#"+name,Input).password=True
                self.query_one("#show_"+name,Button).label="SHOW"

        def toggle_settings(self):
            panel=self.query_one("#settings_panel",Vertical)
            panel.display=not panel.display
            self.query_one("#settings",Button).label="CLOSE SETTINGS" if panel.display else "SETTINGS"
            if not panel.display:
                self.mask_credentials()
            else:
                self.refresh_auth_cards()

        def selected_entry(self):
            jid=self.active_selection_id
            if not jid:
                return None
            for job in self.applied_jobs:
                if job["job_id"]==jid:
                    return jid,job["status"]=="READY"
            if any(q["query_id"]==jid for q in self.applied_queries):
                return jid,True
            return None

        def refresh_selection_actions(self):
            entry=self.selected_entry()
            self.query_one("#selected_query_summary",Static).update(
                f"SELECTED: {entry[0]} / {'APPLIED' if entry[1] else 'PENDING'}" if entry else "SELECTED: NONE")
            locked=self.busy or self.catalog_running or self.active_run is not None
            for name in ("edit_selected","remove_selected","move_selected_up","move_selected_down"):
                self.query_one("#"+name,Button).disabled=locked or not entry or (name=="edit_selected" and not entry[0].startswith("J"))
            self.query_one("#resume_run",Button).disabled=locked or not entry or not entry[1]
            self.query_one("#run_queries",Button).disabled=locked or not self.applied_queries
            self.query_one("#start",Button).disabled=locked or not any(j["status"]=="READY" for j in self.applied_jobs)
            self.query_one("#job_plan",Button).disabled=locked or not any(j["status"]=="PENDING" for j in self.applied_jobs)
            if not entry:
                self.active_selection_id=None

        def choose_job_item(self,listing,option):
            if not option or not option.id:
                return
            self.active_selection_id=option.id
            other_id="pending_job_list" if listing.id=="applied_query_list" else "applied_query_list"
            other=self.query_one("#"+other_id,OptionList)
            with other.prevent(OptionList.OptionHighlighted):
                other.highlighted=None
            self.refresh_selection_actions()

        def on_option_list_option_highlighted(self,event:OptionList.OptionHighlighted):
            if event.option_list.id in ("applied_query_list","pending_job_list") and event.option_list.has_focus:
                self.choose_job_item(event.option_list,event.option)

        def on_option_list_option_selected(self,event:OptionList.OptionSelected):
            if event.option_list.id in ("applied_query_list","pending_job_list"):
                self.choose_job_item(event.option_list,event.option)

        def manage_selected_item(self,action):
            if self.busy or self.catalog_running or self.active_run is not None:
                return
            entry=self.selected_entry()
            if not entry:
                self.info("Select a Q or J first.","warning")
                return
            jid,_=entry
            if jid.startswith("J"):
                self.manage_job(jid,action)
            else:
                self.manage_applied(action,jid)

        def update_pending_job_summary(self):
            from textual.widgets.option_list import Option
            listing=self.query_one("#pending_job_list",OptionList)
            items=[j for j in self.applied_jobs if j["status"]=="PENDING"]
            ids=[j["job_id"] for j in items]
            with listing.prevent(OptionList.OptionHighlighted):
                listing.clear_options()
                for j in items:
                    listing.add_option(Option(self.job_label(j),id=j["job_id"]))
                if ids:
                    listing.highlighted=ids.index(self.active_selection_id) if self.active_selection_id in ids else None
            self.refresh_selection_actions()
            self.query_one("#pending_job_title",Static).update(f"PENDING JOBS — {len(items)} JOB")

        def manage_job(self,jid,action):
            if self.busy or self.active_run is not None or self.catalog_running:
                return
            if action=="edit":
                self.open_job_designer(jid)
                return
            try:
                from oic_all_dim import supervisor_lock
                with supervisor_lock(), applied_list_write_lock(JOB_LIST_PATH):
                    data=read_applied_jobs()
                    entries=data["jobs"]
                    index=next(i for i,j in enumerate(entries) if j["job_id"]==jid)
                    if action=="remove":
                        entries.pop(index)
                    elif action in ("up","down"):
                        group=[i for i,j in enumerate(entries) if j["status"]==entries[index]["status"]]
                        offset=group.index(index)+(-1 if action=="up" else 1)
                        if not 0<=offset<len(group):
                            return
                        other=group[offset]
                        entries[index],entries[other]=entries[other],entries[index]
                    save_applied_jobs(JOB_LIST_PATH,data)
                self.poll_jobs(force=True)
            except Exception as exc:
                self.info(f"{jid}: {exc}","warning")

        def open_job_designer(self,jid=None):
            if self.busy or self.catalog_running or self.active_run is not None:
                return
            try:
                from oic_parallel_collector import launch_terminal_window
                command=[sys.executable,str(Path(__file__).resolve()),"--job-designer","--jobs-file",str(JOB_LIST_PATH)]
                if jid:
                    command+=["--edit-job",jid]
                launch_terminal_window([command],title="OIC | Job Designer",cwd=BASE_DIR,
                    tab_titles=["OIC | Job Designer"],keep_open=False,maximized=True)
            except Exception as exc:
                self.info(f"Job Designer launch failed: {exc}","error")

        def action_prepare_pending_jobs(self):
            if self.busy or self.catalog_running or self.active_run is not None or self.auth_check_running:
                return
            try:
                pending=[j for j in read_applied_jobs()["jobs"] if j["status"]=="PENDING"]
            except Exception as exc:
                self.info(str(exc),"error")
                return
            if not pending:
                self.info("Apply a job in JOB DESIGNER first.","warning")
                return
            self.cancel_auth_timer()
            self.stop_event.clear()
            self.prepare_running=True
            self.offline_operation="JOB PLAN"
            self.set_busy(True)
            self.prepare_pending_jobs_worker(pending,self.catalog_snapshot)

        @work(thread=True,group="prepare-jobs",exclusive=True)
        def prepare_pending_jobs_worker(self,pending,catalogs):
            from oic_all_dim import supervisor_lock,OICDatabase,DB_PATH,recover_old_runs,run_prepare
            errors=[]
            completed=0
            stopped=False
            try:
                with supervisor_lock():
                    db=OICDatabase(DB_PATH)
                    try:
                        db.initialize_schema()
                        recover_old_runs(db)
                        latest={j["job_id"]:j for j in read_applied_jobs()["jobs"]}
                        if any(latest.get(job["job_id"])!=job for job in pending):
                            raise RuntimeError("Pending job queue changed; start JOB PLAN again")
                        for job in pending:
                            if self.stop_event.is_set():
                                stopped=True
                                break
                            jid=job["job_id"]
                            self.call_from_thread(self.job_operation_started,jid,"PREPARING")
                            summary={}
                            def persist(**changes):
                                with applied_list_write_lock(JOB_LIST_PATH):
                                    data=read_applied_jobs()
                                    item=next((j for j in data["jobs"] if j["job_id"]==jid),None)
                                    if not item or item["config"]!=job["config"] or item["status"]!="PENDING":
                                        raise RuntimeError(f"{jid} changed during preparation")
                                    item.update(changes)
                                    item["updated_at"]=datetime.now(timezone.utc).isoformat()
                                    save_applied_jobs(JOB_LIST_PATH,data)
                            def progress(event,**data):
                                if event=="preparation_created":
                                    persist(preparation_id=data["preparation_id"],error=None)
                                elif event=="summary":
                                    summary.update(data["summary"])
                                self.call_from_thread(self.prepare_progress,event,data)
                            try:
                                result=run_prepare(db,catalogs=catalogs,on_progress=progress,stop_event=self.stop_event,
                                    mode="plan",settings=job["config"],job_id=jid,prep_id=job.get("preparation_id"))
                                if result==130:
                                    stopped=True
                                    break
                                prep=summary.get("preparation")
                                saved=db.get_preparation(prep) if prep else None
                                if result==0 and saved and saved["status"]=="READY":
                                    persist(preparation_id=prep,status="READY",error=None)
                                    completed+=1
                                else:
                                    raise ValueError("Plan incomplete")
                            except ValueError as exc:
                                persist(error=str(exc))
                                errors.append(f"{jid}: {exc}")
                            self.call_from_thread(self.poll_jobs,True)
                    finally:
                        db.close()
            except Exception as exc:
                errors.append(str(exc))
            finally:
                self.call_from_thread(self.pending_jobs_finished,completed,errors,stopped or self.stop_event.is_set(),len(pending))

        def job_operation_started(self,jid,state):
            self.active_job_id=jid
            if state.startswith("START COLLECTION"):
                self.all_collection_snapshot=None
            self.query_one("#status",Static).update(f"{jid} / {state}")
            self.update_pending_job_summary()

        def pending_jobs_finished(self,completed,errors,stopped=False,total=0):
            self.active_job_id=None
            self.prepare_running=False
            self.offline_operation=None
            self.set_busy(False)
            self.poll_jobs(force=True)
            self.reload_member_summary()
            self.query_one("#status",Static).update(f"JOB PLAN / {'STOPPED' if stopped else 'INCOMPLETE' if errors else 'READY'} / {completed}/{total} READY / {len(errors)} ERRORS")
            for error in errors:
                self.info(error,"warning")

        def action_export_catalog(self):
            if self.busy or self.catalog_running or self.active_run is not None or self.auth_check_running:
                return
            if not any(fields for _,_,fields in self.catalog_snapshot.values()):
                self.info("CATALOG REQUIRED","warning")
                return
            self.cancel_auth_timer()
            self.stop_event.clear()
            self.offline_operation="EXPORT CATALOG"
            self.set_busy(True)
            self.export_catalog_worker(self.catalog_snapshot)

        @work(thread=True,group="export-catalog",exclusive=True)
        def export_catalog_worker(self,catalogs):
            from oic_all_dim import export_catalog_excel,supervisor_lock
            result=None
            error=None
            try:
                with supervisor_lock():
                    result=export_catalog_excel(catalogs,on_progress=lambda message:self.call_from_thread(
                        self.catalog_export_progress,message),stop=self.stop_event.is_set)
            except Exception as exc:
                error=str(exc)
            finally:
                self.call_from_thread(self.export_catalog_finished,result,error)

        def catalog_export_progress(self,message):
            self.query_one("#status",Static).update(message)

        def export_catalog_finished(self,result,error):
            self.offline_operation=None
            self.set_busy(False)
            label=f"EXPORT CATALOG / SAVED | {result['path']} | {result['sheets']} | Members without caption: {result.get('unmatched_members',0)}" if result else f"EXPORT CATALOG / {'STOPPED' if self.stop_event.is_set() else error} | Previous file retained"
            self.query_one("#status",Static).update(label)
            self.info(label,"success" if result else "error")

        def resume_selected_item(self):
            if self.busy or self.active_run is not None:
                return
            entry=self.selected_entry()
            if not entry:
                self.info("SELECT Q OR J","warning")
            elif not entry[1]:
                self.info("JOB PLAN REQUIRED","warning")
            elif entry[0].startswith("J"):
                self.action_start_collection(entry[0])
            else:
                self.resume_selected_query(entry[0])

        def selection_file(self) -> Path:
            return resolve_output_path(self.output_value()) / "applied_queries.json"

        def select_category(self, code: str) -> None:
            if code in QUERY_PROFILES:
                self.selected_code = code

        def on_select_changed(self, event: Select.Changed) -> None:
            if event.select.id == "cube_select" and event.value in QUERY_PROFILES:
                self.select_category(str(event.value))

        def update_query_summary(self) -> None:
            if not self.is_mounted:
                return
            from textual.widgets.option_list import Option
            listing = self.query_one("#applied_query_list", OptionList)
            with listing.prevent(OptionList.OptionHighlighted):
                listing.clear_options()
                for item in self.applied_queries:
                    cfg = item["query"]
                    label = (f"{item['query_id']}  {cfg['code']}/{cfg.get('cube_type','FY')}"
                             f"  {cfg['cube']}  X:{len(cfg['x'])} Y:{len(cfg['y'])}"
                             f" V:{len(cfg['measures'])}  W:{cfg['workers']}  "
                             f"{self.query_states.get(item['query_id'], 'PLANNED')}")
                    listing.add_option(Option(label, id=item["query_id"]))
                ready=[j for j in self.applied_jobs if j["status"]=="READY"]
                for j in ready:
                    listing.add_option(Option(self.job_label(j),id=j["job_id"]))
                if self.applied_queries or ready:
                    ids = [q["query_id"] for q in self.applied_queries]+[j["job_id"] for j in ready]
                    listing.highlighted = ids.index(self.active_selection_id) if self.active_selection_id in ids else None
            self.query_one("#applied_title", Static).update(
                f"APPLIED — {len(self.applied_queries)} QUERY / {len(ready)} JOB")
            self.refresh_selection_actions()

        def query_config(self) -> dict:
            if not self.applied_queries:
                raise ValueError("Apply at least one query in Query Designer")
            return validate_query(dict(self.applied_queries[0]["query"]))

        def _write_applied_list(self, entries: list[dict]) -> None:
            path = self.selection_file()
            with applied_list_write_lock(path):
                envelope, legacy = read_applied_queries(path)
                # This helper is only used for changes initiated from the App;
                # refuse to overwrite if the on-disk revision moved.
                if (self.selection_revision is not None
                        and path.exists()
                        and envelope["revision"] != self.selection_revision):
                    raise ValueError("Applied List changed in Designer; refresh and retry")
                envelope["queries"] = entries
                save_applied_queries(path, envelope, backup_legacy=legacy)
            self.applied_queries = entries
            self.selection_revision = envelope["revision"]
            self.update_query_summary()

        def manage_applied(self, action: str, item_id=None) -> None:
            if self.active_run is not None:
                self.info("Cannot edit applied list during collection.", "warning")
                return
            listing = self.query_one("#applied_query_list", OptionList)
            selected = listing.highlighted_option
            item_id=item_id or (selected.id if selected else None)
            if item_id is None:
                self.info("Select an Applied Query first.", "warning")
                return
            if self.busy:
                return
            if item_id.startswith("J"):
                self.manage_job(item_id,action)
                return
            if action=="edit":
                self.info("Use QUERY DESIGNER for Q items","warning")
                return
            path = self.selection_file()
            try:
                with applied_list_write_lock(path):
                    envelope, legacy = read_applied_queries(path)
                    entries = envelope["queries"]
                    index = next((i for i, item in enumerate(entries)
                                  if item["query_id"] == item_id), -1)
                    if index < 0:
                        raise ValueError("Applied Query changed; select it again")
                    if action == "remove":
                        entries.pop(index)
                    elif action in ("up", "down"):
                        other = index + (-1 if action == "up" else 1)
                        if not 0 <= other < len(entries):
                            return
                        entries[index], entries[other] = entries[other], entries[index]
                    else:
                        raise ValueError("Unknown Applied Query action")
                    save_applied_queries(path, envelope, backup_legacy=legacy)
                self.applied_queries = envelope["queries"]
                self.selection_revision = envelope["revision"]
                self.applied_config = (self.applied_queries[-1]["query"]
                                       if self.applied_queries else None)
                self.update_query_summary()
                self.info(f"Applied Query {item_id}: {action}", "success")
            except (OSError, ValueError, TimeoutError) as exc:
                self.info(f"Cannot edit Applied List: {exc}", "warning")

        def poll_applied_selection(self) -> None:
            self.poll_jobs()
            path = self.selection_file()
            if not path.is_file():
                return
            try:
                envelope, legacy = read_applied_queries(path)
                revision = envelope["revision"]
                if revision == self.selection_revision:
                    return
                entries = envelope["queries"]
            except (ValueError, TypeError, KeyError, OSError) as exc:
                message = str(exc)
                if getattr(self, "_applied_last_error", None) != message:
                    self._applied_last_error = message
                    self.info(f"Applied List cannot be read: {message}", "warning")
                return
            self._applied_last_error = None
            self.applied_queries = entries
            self.applied_config = entries[-1]["query"] if entries else None
            self.selection_revision = revision
            self.update_query_summary()
            if legacy:
                self.info(
                    f"Loaded {len(entries)} legacy Applied Queries. "
                    "Original file will be backed up and upgraded on next edit/APPLY.",
                    "warning",
                )
            else:
                self.info(f"Applied Query List updated: {len(entries)} queries.", "success")


        # oic_collector.py
        # Replace OICApp.open_query_designer() inside launch_terminal_ui().

        def open_query_designer(self) -> None:
            if self.busy or self.catalog_running:
                return
            if sys.platform != "win32":
                self.info(
                    "Dedicated Query Designer requires Windows.",
                    "error",
                )
                return

            from oic_parallel_collector import launch_terminal_window

            selection = self.selection_file().resolve()
            lock_path = selection.with_suffix(".lock")

            # Prevent opening another instance when the existing
            # Query Designer process is still active.

            if lock_path.exists():
                try:
                    pid = int(
                        lock_path.read_text(
                            encoding="ascii"
                        ).strip()
                    )

                    import ctypes

                    process_handle = ctypes.windll.kernel32.OpenProcess(
                        0x1000,
                        False,
                        pid,
                    )

                    if process_handle:
                        ctypes.windll.kernel32.CloseHandle(
                            process_handle
                        )

                        self.info(
                            "Query Designer is already open.",
                            "warning",
                        )
                        return

                except (OSError, ValueError):
                    pass

                try:
                    lock_path.unlink(missing_ok=True)
                except OSError as exc:
                    self.info(
                        f"Cannot clear stale Designer lock: {exc}",
                        "error",
                    )
                    return

            try:
                selection.parent.mkdir(
                    parents=True,
                    exist_ok=True,
                )

                python_path = str(
                    Path(sys.executable).resolve()
                )

                script_path = str(
                    Path(__file__).resolve()
                )

                designer_command = [
                    python_path,
                    script_path,
                    "--designer",
                    "--selection-file",
                    str(selection),
                    "--category",
                    self.selected_code,
                ]

                mode = launch_terminal_window(
                    [designer_command],
                    title="OIC | Query Designer",
                    cwd=BASE_DIR,
                    tab_titles=["OIC | Query Designer"],
                    keep_open=False,
                    maximized=True,
                )

                self.info(
                    f"Query Designer opened via {mode}.",
                    "success",
                )

            except (OSError, RuntimeError, ValueError) as exc:
                self.info(
                    f"Query Designer launch failed: {exc}",
                    "error",
                )

        def action_prepare_all_dimensions(self, mode="members") -> None:
            if self.auth_check_running:
                self.info("Session validation in progress; retry after validation.", "warning")
                return
            if (self.busy or self.prepare_running or self.catalog_running or
                    self.active_run is not None or self.query_one("#export_verified_catalog", Button).disabled):
                self.info("Another operation is running.", "warning")
                return
            missing = [key for key, (profile, catalog, fields) in self.catalog_snapshot.items()
                       if profile["availability"] != "NOT_AVAILABLE" and
                       (profile["availability"] != "AVAILABLE" or not catalog.get("web_scope_ready") or not fields)]
            if len(self.catalog_snapshot) != len(QUERY_PROFILES) * len(CUBE_TYPES) or missing:
                self.info("GetStructure catalog missing; use REFRESH CATALOGS: " + ", ".join(missing), "warning")
                return
            cookie, token = self.cookie_value(), self.token_value()
            try:
                # The curl benchmark/extraction clients read the same existing
                # .env. Persist the current UI credentials before the handoff.
                if mode!="plan":
                    if self.collect_all_active:
                        self.sync_runtime_credentials()
                    else:
                        self.save_credentials()
                self.last_env_signature = env_signature()
                self.dirty = False
            except OSError:
                self.info("Cannot save credentials for PREPARE.", "error")
                return
            self.cancel_auth_timer()
            self.prepare_running = True
            self.prepare_unresolved = 0
            if mode!="plan":
                self.auth_operation = "VALID"
            self.refresh_auth_cards()
            self.stop_event.clear()
            self.set_busy(True)
            self.query_one("#progress", ProgressBar).update(total=1, progress=0)
            self.query_one("#status", Static).update("PREPARING / Reusing saved catalog")
            self.prepare_mode=mode
            self.prepare_dimensions_worker(self.catalog_snapshot, cookie, token, mode)

        @work(thread=True, group="prepare-all-dimensions", exclusive=True)
        def prepare_dimensions_worker(self, catalogs, cookie, token, mode="members") -> None:
            client = None
            result = 1
            error = None
            failed = False
            try:
                from oic_all_dim import (prepare_from_collector, authentication_lock,
                                         credential_values, publish_credentials, CollectionError, log)
                # Use the existing native curl discovery client; it publishes credentials under the shared lock.
                # Plan-only mode remains fully offline.
                result = prepare_from_collector(catalogs, client,
                    lambda event, **data: self.call_from_thread(self.prepare_progress, event, data),
                    self.stop_event,mode=mode)
            except Exception as exc:
                failed = True
                error = str(exc) if isinstance(exc, (RuntimeError, ValueError)) else type(exc).__name__
            finally:
                try:
                    if client is not None:
                        client.close()
                finally:
                    self.call_from_thread(self.prepare_finished, result, error, failed)

        def prepare_progress(self, event, data) -> None:
            if event=="preparation_created":
                self.info(f"{data['job_id']} / PREPARATION SAVED")
            elif event=="activity":
                self.info(data["message"])
            elif event == "auth_credentials":
                if (data["token"], data["cookie"]) != (self.last_token_value, self.last_cookie_value):
                    self.collection_auth_updated(data["token"], data["cookie"], False)
            elif event == "auth_status":
                state = data["state"]
                if state != self.auth_operation:
                    self.auth_operation = state
                    if state in ("REFRESHING", "RETRYING"):
                        self.cookie_state = "CHECKING"
                        self.cookie_message = data.get("operation", state)
                    elif state == "ERROR":
                        self.cookie_state = "ERROR"
                        self.cookie_message = data.get("operation", state)
                    elif state == "VALID":
                        self.cookie_state = "VALID"
                        self.cookie_message = "Session active"
                    self.refresh_auth_cards()
            elif event == "inventory_snapshot":
                self.member_inventory = data["snapshot"]
                self.update_member_summary()
            elif event == "inventory":
                if data["prep"] != self.member_inventory.get("prep"):
                    return
                cube = self.member_inventory["cubes"].get(data["cube"])
                if cube is not None:
                    cube["hierarchies"][data["hierarchy"]] = data["checkpoint"]
                    self.update_member_summary()
            elif event == "log":
                self.info(data["message"])
            elif event == "phase":
                self.query_one("#status", Static).update(
                    f"PREPARING / {data.get('cube', '')} / {data['phase']} / {data.get('detail', '')}")
            elif event == "cube":
                if "total" in data and data["total"] is not None:
                    self.query_one("#progress", ProgressBar).update(total=max(1,data["total"]), progress=data.get("done",0))
                elif "done" in data:
                    self.query_one("#progress", ProgressBar).update(progress=data["done"])
            elif event == "plan_job":
                self.query_one("#progress", ProgressBar).update(total=max(1,data["total"]),progress=data["index"]-1)
                self.query_one("#status", Static).update(
                    f"PREPARING / {data['cube']} / REQUEST PLAN {data['index']}/{data['total']}")
            elif event == "summary":
                summary=data["summary"]
                self.prepare_unresolved = summary.get("unresolved_fields", 0)
                self.info(f"WEB FIELDS UNRESOLVED: {self.prepare_unresolved:,}", "warning" if self.prepare_unresolved else "info")
                if "recovered_requests" in summary:
                    self.info(f"RECOVERY | {summary['recovered_requests']} requests requeued | {summary.get('requests',{}).get('FAILED',{}).get('requests',0)} terminal failures remain")
                self.info(f"PREPARE SUMMARY | Members {summary.get('discovered_members',0):,} | Jobs {summary.get('jobs',0):,} | Requests {sum(v.get('requests',0) for v in summary.get('requests',{}).values()):,} | Cells {summary.get('coverage',{}).get('planned',0):,}")

        def prepare_finished(self, result, error, failed=False) -> None:
            self.prepare_running = False
            self.set_busy(False)
            status = "FAILED" if failed else "READY" if result == 0 else "STOPPED" if result == 130 else "INCOMPLETE"
            operation="REFRESH MEMBER" if getattr(self,"prepare_mode","members")=="members" else "JOB PLAN"
            label = ("INVENTORY READY" if operation=="REFRESH MEMBER" else "COLLECTION READY") if status=="READY" else operation+" "+status
            if status == "READY" and self.prepare_unresolved:
                label += f" / EXECUTABLE WEB FIELDS ONLY / UNRESOLVED {self.prepare_unresolved:,}"
            self.query_one("#status", Static).update(label)
            self.info(label + (f" / {error}" if error else ""),
                      "success" if status=="READY" else "error" if failed else "warning")
            if status=="READY":
                self.query_one("#progress", ProgressBar).update(total=1,progress=1)
            # Benchmarks may have renewed the shared .env. Adopt the persisted
            # credentials through the existing watcher (no catalog reload).
            self.watch_env_file()
            self.reload_member_summary()
            if failed and error and error.startswith(("AUTH_COOKIE_EXPIRED", "ACCESS_DENIED", "AUTH_TOKEN_EXPIRED", "AUTH_ENDPOINT_ERROR")):
                self.auth_operation = "ERROR"
                self.cookie_state = "SESSION_EXPIRED" if error.startswith("AUTH_COOKIE_EXPIRED") else "NOT CHECKED"
                self.cookie_message = "Edit Cookie before retrying"
            elif self.auth_operation in ("REFRESHING", "RETRYING"):
                self.auth_operation = "IDLE"
                self.cookie_state = "NOT CHECKED"
                self.cookie_message = "Edit Cookie before retrying"
            self.refresh_auth_cards()
            if self.collect_all_active:
                if status=="READY":
                    self.call_after_refresh(self.advance_collect_all)
                else:
                    self.collect_all_active=False
                    self.schedule_armed=False

        def reload_member_summary(self) -> None:
            try:
                import sqlite3
                from oic_all_dim_prepare import inventory_summary
                path=BASE_DIR/"output"/"oic_all_dim"/"oic.db"
                if path.is_file():
                    conn=sqlite3.connect(path.resolve().as_uri()+"?mode=ro",uri=True,timeout=2)
                    try:
                        conn.row_factory=sqlite3.Row
                        conn.execute("BEGIN")
                        self.member_inventory=inventory_summary(conn,self.catalog_snapshot)
                    finally:
                        conn.close()
                else:
                    self.member_inventory=inventory_summary(None,self.catalog_snapshot)
            except Exception as exc:
                self.member_inventory = {"prep": None, "cubes": {}, "error": f"{type(exc).__name__}: {exc}"}
            self.update_member_summary()

        def update_member_summary(self) -> None:
            self.update_catalog_summary()

        def update_catalog_summary(self) -> None:
            from rich.table import Table
            from rich import box
            totals=dict(total=0,verified=0,mapped=0,unverified=0,unsupported=0,selectable=0)
            saved=expected=done=hierarchies=counted=partial=failed=ready=available=0
            views=measures=unresolved_views=unresolved_measures=0
            snapshot=self.member_inventory
            mode,narrow=getattr(self,"_ui_layout",("standard",False))
            matrix=Table(box=box.SQUARE,expand=True,padding=(0,0) if narrow else (0,1),
                         show_header=True,show_lines=mode=="expanded",header_style="bold #91d1e3",border_style="#304352")
            matrix.add_column("Insurance Type",ratio=2,overflow="fold")
            for kind in CUBE_TYPES:
                matrix.add_column(year_labels[kind],ratio=2,overflow="fold")
            for code in QUERY_PROFILES:
                cells=[]
                for kind in CUBE_TYPES:
                    key=f"{code}/{kind}"
                    profile,catalog,_=self.catalog_snapshot.get(key,({}, {}, []))
                    status=profile.get("availability","UNKNOWN")
                    self.catalog_statuses[key]=status
                    available+=status=="AVAILABLE"
                    inventory=snapshot.get("cubes",{}).get(key,{})
                    if status=="NOT_AVAILABLE":
                        cells.append(Text("UNAVAILABLE",style="#8599a5"))
                        continue
                    if not catalog.get("web_scope_ready"):
                        cells.append(Text("CATALOG REQUIRED" if status=="AVAILABLE" else "UNKNOWN",style="#dfbf86"))
                        continue
                    summary=catalog_verification_summary(catalog)
                    views+=catalog.get("view_count",0)
                    measures+=catalog.get("data_count",0)
                    for k in totals:
                        totals[k]+=summary[k]
                    states=list(inventory.get("hierarchies",{}).values())
                    n=inventory.get("total")
                    complete=sum(v["status"] in ("COMPLETE","EMPTY") for v in states)
                    saved+=sum(v["saved"] for v in states)
                    expected+=sum(v["expected"] for v in states if v["expected"] is not None)
                    done+=complete
                    hierarchies+=n or 0
                    counted+=sum(v["expected"] is not None for v in states)
                    partial+=sum(v["status"]=="PARTIAL" for v in states)
                    failed+=sum(v["status"]=="FAILED" or bool(v.get("error")) for v in states)
                    unresolved_views+=inventory.get("unresolved_views",0)
                    unresolved_measures+=inventory.get("unresolved_measures",0)
                    ready+=bool(n and complete==n and not inventory.get("unresolved_views",0))
                    h=f"{complete}/{n}" if n is not None and not snapshot.get("error") else "—"
                    cells.append(Text.assemble((f"Fields {summary['verified']}/{summary['total']}","#91d1e3"),
                                               "\n" if mode=="expanded" or narrow else " | ",
                                               (f"Hierarchies {h}","#79c7aa" if n and complete==n else "#dfbf86")))
                matrix.add_row(category_labels.get(code,code),*cells)
            coverage=100*totals["verified"]/totals["total"] if totals["total"] else 0
            self.query_one("#catalog_status",Static).update(Text(
                f"FIELD CATALOG / GETSTRUCTURE\nCUBES {available}/{len(QUERY_PROFILES)*len(CUBE_TYPES)} | FIELDS {totals['total']:,} | VERIFIED {totals['verified']:,} ({coverage:.2f}%)\n"
                f"MAPPED {totals['mapped']:,} | UNVERIFIED {totals['unverified']:,} | UNSUPPORTED {totals['unsupported']:,}\n"
                f"VIEWS {views:,} | MEASURES {measures:,} | SELECTABLE {totals['selectable']:,}"))
            if snapshot.get("error"):
                member_text="MEMBER INVENTORY / SUMMARY UNAVAILABLE | "+str(snapshot["error"])
            else:
                source="LOCAL" if snapshot.get("prep") else "MULTI-PREPARATION" if any(c.get("source_preparation") for c in snapshot.get("cubes",{}).values()) else "NOT PREPARED"
                member_text=(f"MEMBER INVENTORY / {source}\nMEMBERS {saved:,} / {expected:,} COUNTED | HIERARCHIES {done}/{hierarchies}\n"
                             f"COUNTS {counted}/{hierarchies} | PARTIAL {partial} | FAILED {failed} | READY CUBES {ready}/{available}\n"
                             f"UNRESOLVED VIEWS {unresolved_views:,} | MEASURES {unresolved_measures:,}")
            self.query_one("#member_status",Static).update(Text(member_text))
            self.query_one("#cube_matrix",Static).update(matrix)

        def start_catalog_workflow(self,mode):
            if self.busy or self.active_run is not None or self.catalog_running or self.auth_check_running:
                self.info("Another operation is running.","warning")
                return
            if self.collect_all_active:
                self.sync_runtime_credentials()
            else:
                self.save_credentials()
            self.cancel_auth_timer()
            self.stop_event.clear()
            self.catalog_running=True
            self.set_busy(True)
            self.catalog_workflow_worker(mode,self.cookie_value(),self.token_value())

        @work(thread=True,group="catalog-workflow",exclusive=True)
        def catalog_workflow_worker(self,mode,cookie,token):
            client=None
            errors=[]
            snapshot=None
            try:
                from oic_verify_fields import OICClient as VerifyClient, verify_saved_catalog, safe_error
                from oic_all_dim import ensure_shared_auth,recover_session,needs_auth_recovery,credential_values
                cookie,token=ensure_shared_auth("AH",self.stop_event.is_set)
                client=VerifyClient(cookie,token)
                client.shared_auth=True
                client.auth_stop=self.stop_event.is_set
                for phase in (("catalog","verify") if mode=="all" else (mode,)):
                    for code in QUERY_PROFILES:
                        for kind in CUBE_TYPES:
                            if self.stop_event.is_set():
                                return
                            key=f"{code}/{kind}"
                            while not self.stop_event.is_set():
                                try:
                                    if phase=="catalog":
                                        self.call_from_thread(self.catalog_phase,"REFRESH CATALOG",key)
                                        if jwt_info(client.token)["status"]!="VALID" or int(decode_jwt_payload(client.token).get("exp",0))<=time.time()+120:
                                            client.refresh_token(code)
                                        catalog=discover_fields(code,client.token,client.cookie,cube_type=kind)
                                        current=load_web_catalog(code,kind)
                                        self.call_from_thread(self.catalog_discovery_event,code,kind,current,None)
                                        if any("incomplete XMLA metadata" in str(e) for e in catalog.get("errors",[])):
                                            errors.append(key+" incomplete metadata")
                                    else:
                                        self.call_from_thread(self.catalog_phase,"CHECK VERIFIED",key)
                                        current=load_web_catalog(code,kind)
                                        if not current.get("web_scope_ready"):
                                            if cube_status(code,kind)["status"]=="NOT_AVAILABLE":
                                                break
                                            raise ValueError("Missing web catalog; refresh first")
                                        current=verify_saved_catalog(client,code,kind,current,
                                            stop=self.stop_event.is_set,
                                            progress=lambda n,total: self.call_from_thread(self.catalog_field_progress,key,n,total) if n==total or n%25==0 else None)
                                        self.call_from_thread(self.catalog_discovery_event,code,kind,current,None)
                                except Exception as exc:
                                    if self.stop_event.is_set():
                                        return
                                    if needs_auth_recovery(exc,client.token):
                                        cookie,token=recover_session(self.stop_event.is_set)
                                        client.close()
                                        client=VerifyClient(cookie,token)
                                        client.shared_auth=True
                                        client.auth_stop=self.stop_event.is_set
                                        continue
                                    error=safe_error(exc,(cookie,token,client.cookie,client.token))
                                    if cube_status(code,kind)["status"]=="NOT_AVAILABLE" and not any(x in error.upper() for x in ("SESSION_EXPIRED","SESSION EXPIRED","HTTP 401","HTTP 403")):
                                        self.call_from_thread(self.info,key+" | NOT AVAILABLE","warning")
                                        break
                                    errors.append(key+": "+error[:180])
                                    self.call_from_thread(self.catalog_discovery_event,code,kind,None,error[:180])
                                    if any(x in error.upper() for x in ("SESSION_EXPIRED","SESSION EXPIRED","HTTP 401","HTTP 403")):
                                        return
                                break
                    if errors:
                        break
                if mode in ("all","verify") and not self.stop_event.is_set() and not errors:
                    try:
                        export_verified_catalogs()
                    except (OSError,ValueError) as exc:
                        self.call_from_thread(self.info,"Local verification saved; bundle export failed: "+type(exc).__name__,"warning")
            except Exception as exc:
                errors.append(str(exc)[:180])
            finally:
                if client is not None:
                    try:
                        if client.token and (client.token!=token or client.cookie!=cookie) and not any(x in " ".join(errors).upper() for x in ("SESSION_EXPIRED","SESSION EXPIRED","HTTP 401","HTTP 403")):
                            self.call_from_thread(self.collection_auth_updated,client.token,client.cookie,False)
                    finally:
                        client.close()
                try:
                    from oic_all_dim_prepare import load_all_catalogs
                    snapshot=load_all_catalogs()
                except Exception as exc:
                    errors.append(str(exc)[:180])
                self.call_from_thread(self.catalog_refresh_finished,snapshot,mode,errors)

        def catalog_phase(self,phase,key):
            self.query_one("#status",Static).update(f"{phase} / {key}")

        def catalog_field_progress(self,key,n,total):
            self.query_one("#status",Static).update(f"CHECK VERIFIED / {key} / {n}/{total}")
            self.query_one("#progress",ProgressBar).update(total=max(1,total),progress=n)

        def catalog_refresh_finished(self,snapshot,mode,errors):
            if snapshot is not None:
                self.catalog_snapshot=snapshot
                self.field_catalog=snapshot["MV/FY"][1]
            self.catalog_running=False
            self.set_busy(False)
            self.update_catalog_summary()
            self.reload_member_summary()
            status="STOPPED" if self.stop_event.is_set() else "INCOMPLETE" if errors else "READY"
            self.query_one("#status",Static).update("CATALOG / "+status)
            self.info("CATALOG / "+status+(" / "+"; ".join(errors) if errors else ""),
                      "warning" if errors else "info")
            if self.collect_all_active:
                if status=="READY":
                    self.call_after_refresh(self.advance_collect_all)
                else:
                    self.collect_all_active=False
                    self.schedule_armed=False
            elif mode=="all" and status=="READY" and not self.stop_event.is_set():
                self.action_prepare_all_dimensions(mode="members")

        def catalog_discovery_event(self,code,kind,catalog,error):
            key=f"{code}/{kind}"
            if error:
                self.info(f"{key} refresh/verification failed: {error}","warning")
                return
            if catalog:
                profile=dict(cube_profile(code,kind,discovery=True))
                profile.update(code=code,cube_type=kind,availability=cube_status(code,kind)["status"])
                profile["cube"]=catalog.get("cube") or profile["cube"]
                profile["catalog"]=catalog.get("catalog") or profile["catalog"]
                self.catalog_snapshot[key]=(profile,catalog,catalog["fields"])
                self.update_catalog_summary()
                summary=catalog_verification_summary(catalog)
                self.info(f"{key}: VERIFIED {summary['verified']}/{summary['total']}; {summary['selectable']} selectable.","success")

        # ====================================================
        # SELECTED DATA EXTRACTION / WINDOW HANDOFF
        # ====================================================

        @staticmethod
        def _batch_pid_alive(pid) -> bool:
            try:
                pid = int(pid)
                if pid <= 0 or sys.platform != "win32":
                    return False
                import ctypes
                handle = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
                if not handle:
                    return False
                ctypes.windll.kernel32.CloseHandle(handle)
                return True
            except (TypeError, ValueError, OSError):
                return False

        def reconnect_active_batch(self) -> None:
            root = resolve_output_path(self.output_value()).resolve() / "Runs"
            if not root.is_dir():
                return
            runs = sorted((p for p in root.glob("*") if (p / "batch_config.json").is_file()),
                          reverse=True)
            self.last_run_path = runs[0] if runs else None
            for path in runs:
                manifest_path = path / "batch_manifest.json"
                try:
                    manifest = json.loads(manifest_path.read_text(encoding="utf-8"))
                except (OSError, ValueError):
                    continue
                if (manifest.get("status") in ("RUNNING", "STARTING", "STOPPING")
                        and self._batch_pid_alive(manifest.get("pid"))):
                    self.active_run = path
                    self.last_run_path = path
                    self.set_busy(True)
                    self.query_one("#collection_metrics",Static).update("CUSTOM QUERY BATCH | Per-worker details in worker terminals")
                    self.info(f"Reconnected to active batch: {path.name}", "success")
                    self.poll_selected_run()
                    return

        def _launch_batch_process(self, path: Path) -> None:
            script = BASE_DIR / "oic_parallel_collector.py"
            if not script.is_file():
                raise FileNotFoundError(str(script))
            logfile = path / "batch.log"
            with logfile.open("a", encoding="utf-8") as handle:
                self.batch_process = subprocess.Popen(
                    [sys.executable, str(script), "--batch-run", str(path)],
                    cwd=str(BASE_DIR),
                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                    stdout=handle,
                    stderr=subprocess.STDOUT,
                    close_fds=True,
                )
            self.active_run = path
            self.last_run_path = path
            self.stop_event.clear()
            for name in ("token","cookie","output"):
                self.query_one("#"+name,Input).disabled=True
            for name in ("save","reload","clear_token","clear_cookie"):
                self.query_one("#"+name,Button).disabled=True
            self.query_one("#start", Button).disabled = True
            self.query_one("#stop", Button).disabled = False
            self.set_busy(True)
            self.query_one("#collection_metrics",Static).update("CUSTOM QUERY BATCH | Per-worker details in worker terminals")
            self.query_one("#status", Static).update("STARTING / " + path.name)

        def start_selected_query(self) -> None:
            if self.busy or self.catalog_running:
                return
            if self.active_run is not None:
                self.info("A batch is active. Stop or finish it before restarting.", "warning")
                return
            if not self.applied_queries:
                self.info("APPLY at least one query before START.", "warning")
                return
            try:
                self.save_credentials()
                root = resolve_output_path(self.output_value()).resolve()
                run_id = datetime.now().strftime("%Y%m%d_%H%M%S") + "_" + uuid.uuid4().hex[:6]
                path = root / "Runs" / run_id
                path.mkdir(parents=True, exist_ok=False)
                entries = []
                from oic_parallel_collector import write_json
                for item in self.applied_queries:
                    qid = item["query_id"]
                    config = dict(validate_query(item["query"]))
                    plan = dict(item["task_plan"])
                    if plan.get("query_hash") != query_hash(config):
                        raise ValueError(f"{qid} changed after APPLY; re-apply to plan tasks")
                    config["run_id"] = run_id
                    config["created_at"] = datetime.now(timezone.utc).isoformat()
                    config["output_root"] = str(root)
                    qdir = path / qid
                    qdir.mkdir()
                    write_json(qdir / "query_config.json", config)
                    write_json(qdir / "task_plan.json", plan)
                    entries.append(dict(query_id=qid, code=config["code"],
                                        cube_type=config.get("cube_type", "FY"),
                                        cube=config["cube"], workers=config["workers"],
                                        status="PENDING"))
                write_json(path / "batch_config.json", {
                    "run_id": run_id, "output_root": str(root),
                    "created_at": datetime.now(timezone.utc).isoformat(),
                    "queries": entries,
                })
                self._launch_batch_process(path)
                self.info(f"Batch started: {run_id} / {len(entries)} queries.", "success")
            except Exception as exc:
                self.active_run = None
                self.info(f"Cannot start batch: {type(exc).__name__}: {exc}", "error")

        def resume_selected_query(self,qid=None) -> None:
            if self.busy or self.catalog_running or self.query_one("#export_verified_catalog", Button).disabled:
                return
            if self.active_run is not None:
                self.info("Stop or finish the active batch before RESUME.", "warning")
                return
            root = resolve_output_path(self.output_value()).resolve()
            runs_dir = root / "Runs"
            eligible = sorted((p for p in runs_dir.glob("*")
                               if (p / "batch_config.json").is_file()),
                              reverse=True) if runs_dir.is_dir() else []
            if qid:
                matches=[]
                for candidate in eligible:
                    try:
                        config=json.loads((candidate/"batch_config.json").read_text(encoding="utf-8"))
                        if any(q.get("query_id")==qid for q in config.get("queries",[])):
                            matches.append(candidate)
                    except (OSError,ValueError,TypeError):
                        continue
                eligible=matches
            path = self.last_run_path if self.last_run_path in eligible else (eligible[0] if eligible else None)
            if path is None:
                self.info("No previous batch to resume.", "warning")
                return
            manifest = json.loads((path / "batch_manifest.json").read_text(
                encoding="utf-8")) if (path / "batch_manifest.json").is_file() else {}
            if (manifest.get("status") in ("RUNNING", "STARTING", "STOPPING")
                    and self._batch_pid_alive(manifest.get("pid"))):
                self.info("That batch is still running; do not launch duplicate workers.", "warning")
                return
            if manifest.get("status") == "COMPLETED":
                self.info("The previous batch is already complete.", "warning")
                return
            try:
                (path / "stop.flag").unlink(missing_ok=True)
                (path / "force_stop.flag").unlink(missing_ok=True)
                self._launch_batch_process(path)
                self.info(f"Resuming batch {path.name} from saved chunks.", "success")
            except Exception as exc:
                self.active_run = None
                self.info(f"RESUME failed: {exc}", "error")

        def poll_selected_run(self) -> None:
            if self.active_run is None:
                return
            manifest = {}
            try:
                manifest = json.loads((self.active_run / "batch_manifest.json").read_text(
                    encoding="utf-8"))
            except (FileNotFoundError, OSError, ValueError, TypeError):
                pass
            status = manifest.get("status", "STARTING")
            items = manifest.get("queries", [])
            query_states = {item["query_id"]: item.get("status", "PENDING")
                            for item in items if item.get("query_id")}
            if query_states != self.query_states:
                self.query_states = query_states
                self.update_query_summary()
                completed = sum(value == "COMPLETED" for value in query_states.values())
                self.query_one("#progress", ProgressBar).update(
                    total=max(1, len(query_states)), progress=completed)
            details = " / ".join(f"{q['query_id']}:{q.get('status','?')}"
                                 for q in items[:5])
            self.query_one("#status", Static).update(
                f"BATCH {self.active_run.name} / {status} / {details}"[:190])
            process_failed = (
                self.batch_process is not None and
                self.batch_process.poll() is not None and
                status not in ("COMPLETED", "PARTIAL", "FAILED", "STOPPED")
            )
            if (self.batch_process is None and
                    status in ("RUNNING", "STARTING", "STOPPING") and
                    manifest.get("pid") and
                    not self._batch_pid_alive(manifest.get("pid"))):
                process_failed = True
            if process_failed:
                status = "FAILED"
                self.info(f"Batch supervisor exited unexpectedly. See {self.active_run / 'batch.log'}", "error")
            if status in ("COMPLETED", "PARTIAL", "FAILED", "STOPPED"):
                self.info(f"Batch ended: {self.active_run.name} / {status}.", "success" if status == "COMPLETED" else "warning")
                self.active_run = None
                self.batch_process = None
                self.set_busy(False)
                self.query_one("#collection_metrics",Static).update("WORKER SLOTS — | SPEED — | ETA —")

    # ========================================================
    # DEDICATED QUERY DESIGNER — same Textual framework, separate process.
    # ========================================================

    class OICQueryDesigner(App):
        TITLE = "OIC | Query Designer"
        SUB_TITLE = "AH / FI / MR / MI / MV | FY / UY / AY"
        BINDINGS = [
            Binding("a", "field_to_x", "X / ROWS", show=False),
            Binding("s", "field_to_y", "Y / COLUMNS", show=False),
            Binding("d", "field_to_values", "VALUES", show=False),
            Binding("escape", "cancel", "Cancel", show=True),
        ]

        CSS = button_style+"""
        Screen {
            background: #0D141B;
            color: #DCE5EC;
        }

        Header, Footer {
            background: #141E27;
        }

        #designer_root {
            height: 1fr;
            padding: 0 1;
            overflow-y: auto;
        }

        #designer_title {
            height: 3;
            background: #141E27;
            padding: 1 2;
            color: #9AB4C4;
            text-style: bold;
        }

        #designer_header {
            height: 3;
        }

        #designer_header Select {
            width: 1fr;
        }
        #designer_cube { width: 15; }

        #designer_status {
            width: 2fr;
            padding: 0 1;
        }

        #designer_panels {
            height: 1fr;
            min-height: 39;
        }

        #catalog_left {
            width: 1fr;
            margin-right: 1;
            padding: 0 1;
            border: solid #30404D;
            background: #0D141B;
        }

        #query_right {
            width: 1fr;
            padding: 0 1;
            border: solid #30404D;
            background: #0D141B;
        }

        #catalog_search {
            height: 3;
        }

        #catalog_tree {
            height: 1fr;
            overflow-y: auto;
        }

        #field_description {
            height: 3;
            color: #a8bac6;
        }

        .designer_section {
            height: 1;
            color: #9AB4C4;
            text-style: bold;
        }

        .designer_axis {
            height: 1fr;
            min-height: 9;
            margin-bottom: 0;
        }

        .designer_axis OptionList {
            width: 1fr;
            height: 1fr;
            border: solid #30404D;
            background: #141E27;
        }

        .designer_axis_actions {
            width: 7;
            height: 1fr;
            margin-left: 1;
        }

        .designer_axis_actions Button {
            width: 7;
            min-width: 7;
            height: 3;
            min-height: 3;
            padding: 0;
            content-align: center middle;
        }

        #designer_add_controls {
            height: 3;
        }

        #designer_add_controls Button {
            min-width: 8;
            margin-right: 1;
        }

        #designer_preview {
            height: 5;
            min-height: 3;
            overflow-y: auto;
            color: #b7c9d4;
        }

        #designer_settings {
            height: 3;
        }

        #designer_settings Input {
            width: 1fr;
        }

        #designer_settings Label {
            width: auto;
            padding: 1 1;
        }

        #designer_footer {
            height: 3;
        }

        #designer_footer Button {
            margin-right: 1;
        }
        #duplicate_confirm { background: #534635; }
        #duplicate_cancel { background: #4A3038; }

        #designer_add_controls Button { width: 1fr; }
        #designer_footer { align: right middle; }
        #designer_footer Button { width: auto; min-width: 14; }
        #designer_apply { min-width: 18; }
        .narrow_layout #designer_footer Button { width: 1fr; min-width: 6; }
        .compact_layout #designer_title { height: 1; padding: 0 1; }
        .compact_layout #designer_root { padding: 0; }
        .narrow_layout #designer_panels { layout: vertical; height: auto; }
        .narrow_layout #catalog_left { width: 1fr; height: 20; margin-right: 0; }
        .narrow_layout #query_right { width: 1fr; height: auto; }
        .narrow_layout .designer_axis { height: 9; }
        .narrow_layout #designer_header { layout: vertical; height: auto; }
        .narrow_layout #designer_header Select, .narrow_layout #designer_status { width: 1fr; }
        .narrow_layout #designer_add_controls { layout: grid; grid-size: 3; grid-rows: 3; height: 6; }
        .narrow_layout #designer_footer { layout: grid; grid-size: 2; grid-rows: 3; height: 9; }
        .narrow_layout #designer_settings { height: 9; layout: grid; grid-size: 2; grid-rows: 3; }

        Input {
            background: #141E27;
            color: #e5ebed;
        }
        """

        def __init__(self):
            super().__init__()
            self.code = args.category if args.category in QUERY_PROFILES else "MV"
            self.selection_path = Path(args.selection_file).resolve()
            self.cube_type = "FY"
            self.catalog = load_catalog(self.code, self.cube_type)
            self.fields = {}
            self.chosen = {"x": [], "y": [], "measures": []}
            self.by_category = {}
            self.highlighted_id = None
            self.pending_duplicate = None
            self._changing_cube = False

        def compose(self) -> ComposeResult:
            from textual.widgets import OptionList

            yield Header(show_clock=True)

            with Vertical(id="designer_root"):
                yield Static(
                    "OIC QUERY DESIGNER   /   X = ROWS   •   Y = COLUMNS",
                    id="designer_title",
                )

                with Horizontal(id="designer_header"):
                    yield Select(
                        [
                            (f"{code} — {profile['name']}", code)
                            for code, profile in QUERY_PROFILES.items()
                        ],
                        value=self.code,
                        allow_blank=False,
                        id="designer_category",
                    )

                    yield Select(
                        [(f"{kind} / {status}", kind)
                         for kind, status in cube_options(self.code)],
                        value=self.cube_type, allow_blank=False,
                        id="designer_cube",
                    )
                    yield Static(
                        "CATALOG: CACHE",
                        id="designer_status",
                    )

                with Horizontal(id="designer_panels"):

                    with Vertical(id="catalog_left"):
                        yield Static(
                            "FIELD EXPLORER / OIC CAPTION",
                            classes="designer_section",
                        )

                        yield Input(
                            placeholder="Search CAPTION / GROUP / DATAFIELD / MDX",
                            id="catalog_search",
                        )

                        yield Tree(
                            "OIC FIELD CATALOG",
                            id="catalog_tree",
                        )

                        yield Static(
                            "A = ROWS / S = COLUMNS / D = VALUES",
                            id="field_description",
                        )

                        with Horizontal(id="designer_add_controls"):
                            yield Button(
                                "+ X",
                                id="add_to_x",
                            )

                            yield Button(
                                "+ Y",
                                id="add_to_y",
                            )

                            yield Button(
                                "+ VALUES",
                                id="add_to_values",
                            )

                            yield Button(
                                "RELOAD",
                                id="reload_designer_catalog",
                            )
                            yield Button(
                                "VERIFY",
                                id="verify_designer_field",
                            )

                    with Vertical(id="query_right"):

                        yield Static(
                            "X / ROWS (Axis1)",
                            classes="designer_section",
                        )

                        with Horizontal(classes="designer_axis"):
                            yield OptionList(
                                id="designer_x",
                                compact=True,
                                markup=False,
                            )

                            with Vertical(classes="designer_axis_actions"):
                                yield Button("↑", id="x_up")
                                yield Button("↓", id="x_down")
                                yield Button("×", id="x_remove")

                        yield Static(
                            "Y / COLUMNS (Axis0)",
                            classes="designer_section",
                        )

                        with Horizontal(classes="designer_axis"):
                            yield OptionList(
                                id="designer_y",
                                compact=True,
                                markup=False,
                            )

                            with Vertical(classes="designer_axis_actions"):
                                yield Button("↑", id="y_up")
                                yield Button("↓", id="y_down")
                                yield Button("×", id="y_remove")

                        yield Static(
                            "VALUES / MEASURES",
                            classes="designer_section",
                        )

                        with Horizontal(classes="designer_axis"):
                            yield OptionList(
                                id="designer_values",
                                compact=True,
                                markup=False,
                            )

                            with Vertical(classes="designer_axis_actions"):
                                yield Button("↑", id="value_up")
                                yield Button("↓", id="value_down")
                                yield Button("×", id="value_remove")

                        yield Static(
                            "FILTERS: Not supported without validated mappings",
                            classes="designer_section",
                        )

                        with Horizontal(id="designer_settings"):
                            yield Label("WORKERS")

                            yield Input(
                                value="4",
                                id="designer_workers",
                                type="integer",
                            )

                            yield Label("X CHUNK")

                            yield Input(
                                value="1",
                                id="designer_x_chunk",
                                type="integer",
                            )

                            yield Label("Y CHUNK")

                            yield Input(
                                value="20",
                                id="designer_y_chunk",
                                type="integer",
                            )

                        yield Static(
                            "QUERY PREVIEW / LOCAL ONLY",
                            classes="designer_section",
                        )

                        yield Static(
                            "Choose mapped fields, then Preview.",
                            id="designer_preview",
                        )

                with Horizontal(id="designer_footer"):
                    yield Button(
                        "PREVIEW",
                        id="designer_preview_button",
                    )

                    yield Button(
                        "APPLY SELECTION",
                        id="designer_apply",
                        variant="success",
                    )

                    yield Button(
                        "ADD ANYWAY",
                        id="duplicate_confirm",
                    )
                    yield Button(
                        "CANCEL DUPLICATE",
                        id="duplicate_cancel",
                    )
                    yield Button(
                        "CLOSE DESIGNER",
                        id="designer_cancel",
                    )

            yield Footer()

        def on_resize(self,event):
            if self.is_mounted:
                apply_ui_layout(self,event.size.width,event.size.height)

        def on_mount(self) -> None:
            apply_ui_layout(self,self.size.width,self.size.height)
            self.selection_path.parent.mkdir(parents=True, exist_ok=True)
            self.selection_path.with_suffix(".lock").write_text(
                str(os.getpid()), encoding="ascii")
            self.query_one("#duplicate_confirm", Button).display = False
            self.query_one("#duplicate_cancel", Button).display = False
            self._restore_previous_selection()
            self.update_catalog(self.code, self.cube_type)

        def on_unmount(self) -> None:
            lock = self.selection_path.with_suffix(".lock")
            try:
                if lock.read_text(encoding="ascii") == str(os.getpid()):
                    lock.unlink(missing_ok=True)
            except OSError:
                pass

        def _restore_previous_selection(self) -> None:
            try:
                envelope, _ = read_applied_queries(self.selection_path)
                items = envelope["queries"]
                if not items:
                    return
                previous = validate_query(items[-1]["query"])
                if int(previous.get("schema_version", 1)) != SCHEMA_VERSION:
                    return
                self.code = previous["code"]
                self.cube_type = previous.get("cube_type", "FY")
                self.by_category[(self.code, self.cube_type)] = {
                    axis: list(previous["selection_ids"].get(axis, []))
                    for axis in self.chosen
                }
                self._changing_cube = True
                self.query_one("#designer_category", Select).value = self.code
                control = self.query_one("#designer_cube", Select)
                control.set_options([(f"{kind} / {status}", kind)
                                     for kind, status in cube_options(self.code)])
                control.value = self.cube_type
                self._changing_cube = False
                for name, key in (("workers", "designer_workers"),
                                  ("x_chunk", "designer_x_chunk"),
                                  ("y_chunk", "designer_y_chunk")):
                    self.query_one("#" + key, Input).value = str(previous[name])
            except (OSError, ValueError, TypeError, KeyError):
                self._changing_cube = False

        def update_catalog(self, code: str, cube_type: str | None = None) -> None:
            self.code = code
            self.cube_type = cube_type or self.cube_type
            self.catalog = load_catalog(code, self.cube_type)
            self.fields = {field["id"]: field for field in self.catalog["fields"]}
            previous = self.by_category.get((code, self.cube_type), {})
            self.chosen = {
                axis: [item for item in previous.get(axis, [])
                       if item in self.fields and
                       self.fields[item].get("status") in ("MAPPED", "VERIFIED")]
                for axis in ("x", "y", "measures")
            }
            self.highlighted_id = None
            self.refresh_tree()
            self.refresh_layout()
            availability = cube_status(code, self.cube_type)["status"]
            summary = catalog_verification_summary(self.catalog)
            self.query_one("#designer_status", Static).update(
                f"CATALOG {code}/{self.cube_type}: {availability} | {self.catalog['source']} | "
                f"VERIFIED {summary['verified']}/{summary['total']} "
                f"({summary['coverage']:.2f}%) | MAPPED {summary['mapped']} | "
                f"UNVERIFIED {summary['unverified']} | UNSUPPORTED {summary['unsupported']} | "
                f"SELECTABLE {summary['selectable']}")

        def on_select_changed(self, event: Select.Changed) -> None:
            if self._changing_cube:
                return
            if event.select.id not in ("designer_category", "designer_cube"):
                return
            next_code = (str(event.value) if event.select.id == "designer_category"
                         else self.code)
            next_type = (str(event.value) if event.select.id == "designer_cube"
                         else "FY" if next_code != self.code else self.cube_type)
            if next_code not in QUERY_PROFILES or next_type not in CUBE_TYPES:
                return
            if (next_code, next_type) == (self.code, self.cube_type):
                return
            self.by_category[(self.code, self.cube_type)] = {
                axis: list(value) for axis, value in self.chosen.items()
            }
            if next_code != self.code:
                self._changing_cube = True
                select = self.query_one("#designer_cube", Select)
                select.set_options([(f"{kind} / {status}", kind)
                                    for kind, status in cube_options(next_code)])
                select.value = next_type
                self._changing_cube = False
            self.update_catalog(next_code, next_type)
            self.cancel_duplicate()

        @work(thread=True, group="designer-discovery", exclusive=True)
        def refresh_catalog_worker(self) -> None:
            code, cube_type = self.code, self.cube_type
            env = read_env()
            try:
                result = discover_fields(code, env.get("OIC_BEARER_TOKEN", ""),
                                         env.get("OIC_COOKIE", ""),
                                         cube_type=cube_type)
                self.call_from_thread(self.catalog_refreshed, code, cube_type, result, None)
            except Exception as exc:
                self.call_from_thread(self.catalog_refreshed, code, cube_type, None, str(exc)[:200])

        @work(thread=True, group="designer-verify", exclusive=True)
        def verify_selected_field(self) -> None:
            item = self.highlighted_id
            field = self.fields.get(item)
            if not field:
                self.call_from_thread(self.show_error, "Select a field in the Tree first")
                return
            env = read_env()
            code, cube_type = self.code, self.cube_type
            try:
                result = verify_field(code, cube_type, item,
                                      env.get("OIC_BEARER_TOKEN", ""),
                                      env.get("OIC_COOKIE", ""))
                self.call_from_thread(
                    self.field_verified, code, cube_type, result["caption"])
            except Exception as exc:
                self.call_from_thread(self.show_error, f"VERIFY FAILED: {exc}")

        def field_verified(self, code: str, cube_type: str, caption: str) -> None:
            if (code, cube_type) == (self.code, self.cube_type):
                self.by_category[(code, cube_type)] = {
                    axis: list(v) for axis, v in self.chosen.items()
                }
                self.update_catalog(code, cube_type)
            self.query_one("#designer_preview", Static).update(
                f"VERIFIED {code}/{cube_type}: {caption} — XMLA Execute successful")

        def on_input_changed(self, event: Input.Changed) -> None:
            if event.input.id == "catalog_search":
                self.refresh_tree()

        def refresh_tree(self) -> None:
            search = (
                self.query_one("#catalog_search", Input)
                .value.casefold()
                .strip()
            )

            tree = self.query_one("#catalog_tree", Tree)
            tree.root.remove_children()

            groups = {}
            folders = {}
            xmla_groups = {}
            xmla_folders = {}

            visible = 0

            fields = self.catalog["fields"]

            # Existing selectable OIC identifiers.
            # Compare MDX identifiers, not display captions.
            existing_mdx = {
                (
                    field["type"],
                    str(field["mdx"]).strip().casefold(),
                )
                for field in fields
                if field.get("source") == "GETSTRUCTURE"
                and field.get("status") in ("MAPPED", "VERIFIED")
                and field.get("mdx")
            }

            # Preserve the original OIC field order.
            # Display additional XMLA fields after existing fields.
            ordered_fields = sorted(
                fields,
                key=lambda field: (
                    field.get("source") == "XMLA_DISCOVER"
                ),
            )

            displayed_xmla = set()

            for field in ordered_fields:
                caption = field.get(
                    "caption",
                    field.get("display", ""),
                )

                field_type = field.get("type")
                source = field.get("source")
                status = field.get("status")
                mdx = str(field.get("mdx") or "").strip()

                details = field.get("details") or {}

                is_xmla = source == "XMLA_DISCOVER"

                # Hide duplicate XMLA identifiers when the same
                # selectable identifier already exists in GetStructure.
                if is_xmla and mdx:
                    identifier = (
                        field_type,
                        mdx.casefold(),
                    )

                    if identifier in existing_mdx:
                        continue

                    if identifier in displayed_xmla:
                        continue

                # Preserve original OIC groups and folders.
                group = field.get("group_dimension") or (
                    "ข้อมูล"
                    if field_type == "MEASURE"
                    else "มุมมอง"
                )

                folder = field.get("dimension") or ""

                xmla_folder = ""

                if is_xmla:
                    # Apply dynamically to all insurance categories
                    # and all FY / UY / AY cubes.
                    group = (
                        "ข้อมูล"
                        if field_type == "MEASURE"
                        else "มุมมอง"
                    )

                    if field_type == "DIMENSION":
                        # Extract the actual Dimension name.
                        #
                        # Example:
                        # [DIM CT COUNTRY INS].[COUNTRY NAME EN]
                        #
                        # Folder:
                        # DIM CT COUNTRY INS

                        match = re.match(
                            r"^\[((?:[^\]]|\]\])+)\]\.",
                            mdx,
                        )

                        if match:
                            xmla_folder = (
                                match.group(1)
                                .replace("]]", "]")
                                .strip()
                            )
                        else:
                            xmla_folder = (
                                folder
                                or details.get("DIMENSION_UNIQUE_NAME")
                                or "OTHER DIMENSIONS"
                            )

                    elif field_type == "MEASURE":
                        # Use the existing Measure Display Folder
                        # when available.
                        xmla_folder = (
                            details.get("MEASURE_DISPLAY_FOLDER")
                            or folder
                            or ""
                        )

                # Search original captions, metadata, identifiers,
                # and additional XMLA folders.
                terms = " ".join(
                    str(value or "")
                    for value in (
                        caption,
                        group,
                        folder,
                        xmla_folder,
                        mdx,
                        source,
                        details.get("DATAFIELD"),
                        details.get("DATATABLE"),
                    )
                )

                if search and search not in terms.casefold():
                    continue

                # Create the main OIC group.
                if group not in groups:
                    groups[group] = tree.root.add(
                        group,
                        expand=True,
                    )

                parent = groups[group]

                # ============================================
                # ADDITIONAL XMLA FIELDS
                # ============================================

                if is_xmla:
                    if group not in xmla_groups:
                        xmla_groups[group] = parent.add(
                            "XMLA ADDITIONAL FIELDS",
                            expand=bool(search),
                        )

                    parent = xmla_groups[group]

                    if xmla_folder:
                        folder_key = (
                            group,
                            xmla_folder,
                        )

                        if folder_key not in xmla_folders:
                            xmla_folders[folder_key] = parent.add(
                                xmla_folder,
                                expand=bool(search),
                            )

                        parent = xmla_folders[folder_key]

                # ============================================
                # ORIGINAL OIC FIELDS
                # ============================================

                elif folder:
                    folder_key = (
                        group,
                        folder,
                    )

                    if folder_key not in folders:
                        folders[folder_key] = parent.add(
                            folder,
                            expand=True,
                        )

                    parent = folders[folder_key]

                # ============================================
                # FIELD STATUS
                # ============================================

                if status == "UNSUPPORTED":
                    suffix = "  [UNSUPPORTED]"

                elif status not in ("MAPPED", "VERIFIED"):
                    suffix = "  [UNVERIFIED]"

                else:
                    suffix = ""

                parent.add_leaf(
                    caption + suffix,
                    data=field["id"],
                )

                if is_xmla and mdx:
                    displayed_xmla.add(
                        (
                            field_type,
                            mdx.casefold(),
                        )
                    )

                visible += 1

            tree.root.expand()

            self.query_one(
                "#field_description",
                Static,
            ).update(
                f"{visible} visible / "
                f"{len(fields)} total"
                " · A = ROWS / S = COLUMNS / D = VALUES"
            )

        def on_tree_node_highlighted(self, event: Tree.NodeHighlighted) -> None:
            if event.control.id == "catalog_tree":
                self.highlighted_id = event.node.data if isinstance(event.node.data, str) else None

        def on_tree_node_selected(self, event: Tree.NodeSelected) -> None:
            if event.control.id != "catalog_tree":
                return
            item = event.node.data
            if not isinstance(item, str) or item not in self.fields:
                return
            self.highlighted_id = item
            field = self.fields[item]
            if field["type"] == "MEASURE":
                self.toggle_value(item)
            else:
                self.query_one("#field_description", Static).update(
                    f"{field['caption']} · {field.get('status')} · "
                    f"{field.get('mapping_reason', 'Select A=ROWS / S=COLUMNS')}"
                )

        def action_field_to_x(self) -> None:
            self.move_field("x")

        def action_field_to_y(self) -> None:
            self.move_field("y")

        def action_field_to_values(self) -> None:
            if isinstance(self.focused, Input):
                return

            item = self.highlighted_id
            field = self.fields.get(item)

            if field and field["type"] == "MEASURE":
                self.toggle_value(item)

        def move_field(self, axis: str) -> None:
            if isinstance(self.focused, Input):
                return

            item = self.highlighted_id
            field = self.fields.get(item)

            if not field or field["type"] != "DIMENSION":
                return

            if (
                field.get("status") not in ("MAPPED", "VERIFIED")
                or not field.get("mdx")
            ):
                self.show_error(
                    f"{field['caption']}: "
                    f"mapping not available ({field.get('status')}): "
                    f"{field.get('mapping_reason', 'No verified MDX identifier')}"
                )
                return

            if item in self.chosen[axis]:
                return

            for selected in self.chosen["x"] + self.chosen["y"]:
                if (
                    selected != item
                    and self.fields[selected].get("mdx") == field["mdx"]
                ):
                    self.show_error(
                        "The hierarchy is already selected "
                        "under another display item"
                    )
                    return

            other_axis = "y" if axis == "x" else "x"

            if item in self.chosen[other_axis]:
                self.chosen[other_axis].remove(item)
                self.refresh_axis(other_axis)

            self.chosen[axis].append(item)

            if (
                axis == "y"
                and field["mdx"] == QUERY_PROFILES[self.code].get("year")
                and self.query_one(
                    "#designer_y_chunk",
                    Input,
                ).value == "20"
            ):
                self.query_one(
                    "#designer_y_chunk",
                    Input,
                ).value = "1"

            self.refresh_axis(
                axis,
                select_id=item,
            )

        def toggle_value(self, item: str) -> None:
            field = self.fields.get(item)

            if not field or field["type"] != "MEASURE":
                return

            if item in self.chosen["measures"]:
                self.chosen["measures"].remove(item)

            elif (
                field.get("status") not in ("MAPPED", "VERIFIED")
                or not field.get("mdx")
            ):
                self.show_error(
                    f"{field['caption']}: "
                    f"{field.get('status')} — "
                    f"{field.get('mapping_reason', 'mapping not verified')}"
                )
                return

            elif any(
                self.fields[selected].get("mdx") == field["mdx"]
                for selected in self.chosen["measures"]
            ):
                self.show_error(
                    "This base Measure is already selected"
                )
                return

            else:
                self.chosen["measures"].append(item)

            self.refresh_axis(
                "measures",
                select_id=item,
            )

        def refresh_axis(
            self,
            axis: str,
            select_id: str | None = None,
        ) -> None:
            from textual.widgets import OptionList
            from textual.widgets.option_list import Option

            control = {
                "x": "designer_x",
                "y": "designer_y",
                "measures": "designer_values",
            }[axis]

            widget = self.query_one(
                f"#{control}",
                OptionList,
            )

            items = self.chosen[axis]

            previous = widget.highlighted_option
            previous_id = (
                previous.id
                if previous is not None
                else None
            )

            current_ids = [
                option.id
                for option in widget.options
            ]

            if current_ids == items:
                return

            widget.clear_options()
            widget.add_options(
                [
                    Option(
                        f"{index + 1}. "
                        f"{self.fields[item]['caption']}",
                        id=item,
                    )
                    for index, item in enumerate(items)
                ]
            )

            if not items:
                widget.highlighted = None
                return

            target = (
                select_id
                if select_id in items
                else previous_id
                if previous_id in items
                else items[-1]
            )

            widget.highlighted = items.index(target)

        def refresh_layout(self) -> None:
            for axis in ("x", "y", "measures"):
                self.refresh_axis(axis)

        def modify_axis(self, operation: str) -> None:
            from textual.widgets import OptionList

            axis = (
                "measures"
                if operation.startswith("value_")
                else operation[0]
            )

            control = {
                "x": "designer_x",
                "y": "designer_y",
                "measures": "designer_values",
            }[axis]

            widget = self.query_one(
                f"#{control}",
                OptionList,
            )

            selected = widget.highlighted_option

            if selected is None:
                self.show_error(
                    "Select a field in that axis first"
                )
                return

            item = selected.id
            items = self.chosen[axis]

            if item not in items:
                self.show_error(
                    "Select a field in that axis first"
                )
                return

            index = items.index(item)

            if operation.endswith("remove"):
                items.pop(index)

                target = (
                    items[min(index, len(items) - 1)]
                    if items
                    else None
                )

            else:
                next_index = (
                    index - 1
                    if operation.endswith("up")
                    else index + 1
                )

                if not 0 <= next_index < len(items):
                    return

                items[index], items[next_index] = (
                    items[next_index],
                    items[index],
                )

                target = item

            self.refresh_axis(
                axis,
                select_id=target,
            )
        def build_query(self) -> dict:
            profile = cube_profile(self.code, self.cube_type)

            selections = {
                axis: list(self.chosen[axis])
                for axis in ("x", "y", "measures")
            }

            if not selections["x"]:
                raise ValueError("Select at least one X / ROWS field")

            if not selections["y"]:
                raise ValueError("Select at least one Y / COLUMNS field")

            if not selections["measures"]:
                raise ValueError("Select at least one VALUES / MEASURES field")

            selected_ids = list(dict.fromkeys(
                selections["x"]
                + selections["y"]
                + selections["measures"]
            ))

            selected_fields = []

            for item in selected_ids:
                field = self.fields.get(item)

                if field is None:
                    raise ValueError(
                        f"Selected field not found: {item}"
                    )

                if (
                    field.get("status") not in ("MAPPED", "VERIFIED")
                    or not field.get("mdx")
                ):
                    raise ValueError(
                        f"Field cannot be applied: "
                        f"{field.get('caption', item)}"
                    )

                selected_fields.append({
                    "id": field["id"],
                    "mdx": field["mdx"],
                    "caption": field["caption"],
                    "type": field["type"],
                    "status": field["status"],
                })

            config = {
                "schema_version": SCHEMA_VERSION,
                "code": self.code,
                "cube_type": self.cube_type,
                "cube": profile["cube"],
                "catalog": profile["catalog"],
                "x": [
                    self.fields[item]["mdx"]
                    for item in selections["x"]
                ],
                "y": [
                    self.fields[item]["mdx"]
                    for item in selections["y"]
                ],
                "measures": [
                    self.fields[item]["mdx"]
                    for item in selections["measures"]
                ],
                "selection_ids": selections,
                "selected_fields": selected_fields,
                "filters": [],
                "workers": int(
                    self.query_one(
                        "#designer_workers", Input
                    ).value
                ),
                "x_chunk": int(
                    self.query_one(
                        "#designer_x_chunk", Input
                    ).value
                ),
                "y_chunk": int(
                    self.query_one(
                        "#designer_y_chunk", Input
                    ).value
                ),
                "timeout": 60,
                "delay": 1.0,
            }

            return validate_query(config)
        
        def preview_query(self) -> None:
            try:
                query = self.build_query()
                mdx = selected_mdx(query)

                self.query_one(
                    "#designer_preview",
                    Static,
                ).update(
                    f"CODE: {query['code']} / {query.get('cube_type', 'FY')} / {query['cube']}\n"
                    f"X ROWS (Axis1): {len(query['x'])}   "
                    f"Y COLUMNS (Axis0): {len(query['y'])}   "
                    f"VALUES: {len(query['measures'])}\n"
                    f"Workers: {query['workers']}  "
                    f"Chunks: {query['x_chunk']} × {query['y_chunk']}\n"
                    f"NOTE: CrossJoin queries may be expensive.\n"
                    f"{mdx}"
                )

            except Exception as exc:
                self.show_error(
                    f"PREVIEW FAILED: {type(exc).__name__}: {exc}"
                )

        def show_error(self, message: str) -> None:
            self.query_one("#designer_preview", Static).update("VALIDATION: " + message[:450])

        def cancel_duplicate(self) -> None:
            self.pending_duplicate = None
            self.query_one("#duplicate_confirm", Button).display = False
            self.query_one("#duplicate_cancel", Button).display = False

        def apply_selection(self, force_duplicate: bool = False) -> None:
            try:
                from oic_parallel_collector import build_selected_task_plan
                config = self.build_query()
                fingerprint = applied_query_identity(config)
                selection = self.selection_path

                if force_duplicate and self.pending_duplicate != fingerprint:
                    self.cancel_duplicate()
                    raise ValueError(
                        "Query changed after duplicate warning; press APPLY again"
                    )

                with applied_list_write_lock(selection):
                    envelope, legacy = read_applied_queries(selection)
                    entries = envelope["queries"]

                    duplicate = next(
                        (item for item in entries
                         if applied_query_identity(item["query"]) == fingerprint),
                        None,
                    )
                    if duplicate and not force_duplicate:
                        self.pending_duplicate = fingerprint
                        self.query_one("#duplicate_confirm", Button).display = True
                        self.query_one("#duplicate_cancel", Button).display = True
                        self.show_error(
                            f"DUPLICATE: matches {duplicate['query_id']} "
                            "(same category, cube, X, Y, VALUES, Filters). "
                            "Press ADD ANYWAY or CANCEL DUPLICATE."
                        )
                        return

                    # Stable, monotonic IDs: never reuse removed Query IDs.
                    sequence = int(envelope["next_query_sequence"])
                    existing_ids = {item["query_id"] for item in entries}
                    query_id = f"Q{sequence:03d}"
                    while query_id in existing_ids:
                        sequence += 1
                        query_id = f"Q{sequence:03d}"
                    config["query_id"] = query_id
                    plan = build_selected_task_plan(config)
                    entries.append({
                        "query_id": query_id,
                        "query": config,
                        "task_plan": plan,
                        "applied_at": datetime.now(timezone.utc).isoformat(),
                    })
                    envelope["next_query_sequence"] = sequence + 1
                    save_applied_queries(
                        selection, envelope, backup_legacy=legacy,
                    )

                self.cancel_duplicate()
                self.query_one("#designer_preview", Static).update(
                    f"APPLIED {query_id} / {config['code']}/"
                    f"{config.get('cube_type', 'FY')} / {config['cube']}\n"
                    f"Prepared {len(plan['assignments'])} worker allocations. "
                    "Task count is DYNAMIC until member discovery.\n"
                    f"APPLIED QUERIES: {len(entries)}. "
                    "Designer remains open."
                )
            except Exception as exc:
                self.show_error(
                    f"APPLY FAILED: {type(exc).__name__}: {exc}"
                )

        def catalog_refreshed(self, code: str, cube_type: str,
                              catalog: dict | None, error: str | None):
            if code == self.code and cube_type == self.cube_type:
                self.by_category[(code, cube_type)] = {
                    axis: list(v) for axis, v in self.chosen.items()
                }
                self._changing_cube = True
                control = self.query_one("#designer_cube", Select)
                control.set_options([(f"{kind} / {status}", kind)
                                     for kind, status in cube_options(code)])
                control.value = cube_type
                self._changing_cube = False
                self.update_catalog(code, cube_type)
            if error:
                self.show_error("Live refresh failed; saved catalog loaded: " + error)

        def action_cancel(self) -> None:
            self.exit()

        def on_button_pressed(
            self,
            event: Button.Pressed,
        ) -> None:
            operation = event.button.id

            if operation == "add_to_x":
                self.move_field("x")

            elif operation == "add_to_y":
                self.move_field("y")

            elif operation == "add_to_values":
                self.action_field_to_values()

            elif operation in (
                "x_up",
                "x_down",
                "x_remove",
                "y_up",
                "y_down",
                "y_remove",
                "value_up",
                "value_down",
                "value_remove",
            ):
                self.modify_axis(operation)

            elif operation == "reload_designer_catalog":
                self.refresh_catalog_worker()
            elif operation == "verify_designer_field":
                self.verify_selected_field()

            elif operation == "designer_preview_button":
                self.preview_query()

            elif operation == "designer_apply":
                self.apply_selection()

            elif operation == "duplicate_confirm":
                self.apply_selection(force_duplicate=True)
            elif operation == "duplicate_cancel":
                self.cancel_duplicate()
            elif operation == "designer_cancel":
                self.action_cancel()

    # ========================================================
    # LAUNCH TEXTUAL APPLICATION
    # ========================================================

    if return_app:
        return OICApp()
    if getattr(args,"job_designer",False):
        with applied_list_write_lock(Path(args.jobs_file).with_suffix(".designer")):
            OICJobDesigner().run()
    elif getattr(args, "designer", False):
        OICQueryDesigner().run()
    else:
        OICApp().run()

def launch_auto_auth() -> None:
    import os
    import sys
    import shutil
    import subprocess
    from pathlib import Path

    project_root = Path(__file__).resolve().parent
    auth_script = project_root / "oic_auto_auth.py"

    if not auth_script.is_file():
        print(
            "AUTO AUTH: oic_auto_auth.py not found",
            file=sys.stderr,
        )
        return

    try:
        from oic_auto_auth import auto_auth_running

        if auto_auth_running():
            return

        if os.name != "nt":
            print(
                "AUTO AUTH: Windows is required",
                file=sys.stderr,
            )
            return

        wt = shutil.which("wt.exe") or shutil.which("wt")

        if wt:
            try:
                result = subprocess.run(
                    [
                        wt,
                        "-w", "new",
                        "new-tab",
                        "--startingDirectory", str(project_root),
                        "--title", "OIC AUTO AUTH",
                        "--suppressApplicationTitle",
                        sys.executable,
                        str(auth_script),
                    ],
                    cwd=str(project_root),
                    check=False,
                    timeout=15,
                )

                if result.returncode == 0:
                    return

            except (OSError, subprocess.TimeoutExpired):
                pass

        # Visible console fallback when Windows Terminal
        # is unavailable or fails to launch.

        subprocess.Popen(
            [
                sys.executable,
                str(auth_script),
            ],
            cwd=str(project_root),
            creationflags=subprocess.CREATE_NEW_CONSOLE,
        )

    except Exception as exc:
        print(
            f"AUTO AUTH LAUNCH FAILED: {type(exc).__name__}: {exc}",
            file=sys.stderr,
        )

    # Actual window launch requires verification on Windows.



# ============================================================
# ENTRY POINT
# ============================================================


def latest_full_collection(db, catalogs, job_id=None):
    """
    Find the latest full collection or the exact START ALL job.

    An explicit job_id must never fall back to an older collection.
    """

    scope = {
        key
        for key, (profile, _, _) in catalogs.items()
        if profile["availability"] != "NOT_AVAILABLE"
    }

    rows = db.conn.execute("""
        SELECT p.*
        FROM oic_preparations p
        ORDER BY max(
            p.created_at,
            coalesce(
                (
                    SELECT max(r.created_at)
                    FROM oic_runs r
                    WHERE r.prep = p.id
                ),
                0
            )
        ) DESC, p.id DESC
    """)

    for row in rows:

        summary = json.loads(
            row["summary_json"] or "{}"
        )

        if job_id is not None:

            if summary.get("job_id") == job_id:
                return dict(row)

            continue

        settings = summary.get("plan_settings") or {}

        if (
            summary.get("scope") != "WEB_ONLY"
            or not settings
        ):
            continue

        keys = {
            r[0]
            for r in db.conn.execute(
                """
                SELECT DISTINCT cube
                FROM oic_jobs
                WHERE prep = ?
                """,
                (row["id"],),
            )
        }

        internal = str(
            summary.get("job_id") or ""
        ).startswith("ALL-")

        if (
            (keys or internal)
            and set(settings.get("scope") or keys) == scope
        ):
            return dict(row)

    return None


def select_collect_all_mode(auto_resume=False):
    """
    Resume the latest START ALL operation, including preparation
    interrupted before the full collection plan was created.

    Only the selected operation is persisted.
    Existing SQLite and catalog checkpoints remain unchanged.

    Runtime state:
        output/oic_all_dim/start_all_selection.json
    """

    from oic_all_dim import (
        OICDatabase,
        DB_PATH,
        process_alive,
        supervisor_lock,
    )

    from oic_all_dim_prepare import (
        load_all_catalogs,
        plan_settings,
        normalize_settings,
    )

    catalogs = load_all_catalogs()

    selection_path = DB_PATH.with_name(
        "start_all_selection.json"
    )

    def load_selection():

        if not selection_path.is_file():
            return None

        try:

            selection = json.loads(
                selection_path.read_text(
                    encoding="utf-8"
                )
            )

            if not isinstance(selection, dict):
                raise ValueError("Invalid selection")

            if selection.get("mode") != "new":
                raise ValueError("Invalid saved mode")

            job_id = selection.get("job_id")

            if (
                not isinstance(job_id, str)
                or not job_id.startswith("ALL-")
            ):
                raise ValueError("Invalid saved job ID")

            selection["config"] = normalize_settings(
                selection["config"]
            )

            return selection

        except (OSError, ValueError, KeyError, TypeError) as exc:

            raise RuntimeError(
                "Saved START ALL selection is invalid. "
                "Use START NEW COLLECTION to replace it."
            ) from exc

    def save_selection(selection):

        selection_path.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        temporary = selection_path.with_name(
            f"start_all_selection_{uuid.uuid4().hex}.tmp"
        )

        try:

            with temporary.open(
                "w",
                encoding="utf-8",
            ) as stream:

                json.dump(
                    selection,
                    stream,
                    ensure_ascii=False,
                    indent=2,
                )

                stream.flush()
                os.fsync(stream.fileno())

            os.replace(
                temporary,
                selection_path,
            )

        finally:

            temporary.unlink(missing_ok=True)

    def inspect(details=True, selection=None):

        db = (
            OICDatabase(DB_PATH)
            if DB_PATH.is_file()
            else None
        )

        try:

            latest = None
            recent = None
            coverage = {}
            live = []

            if db:

                for run in db.active_runs():

                    supervisor = process_alive(
                        run["supervisor_pid"],
                        run["supervisor_created"],
                    )

                    workers = any(
                        process_alive(
                            worker["pid"],
                            worker["created"],
                        )
                        for worker in db.workers(run["id"])
                    )

                    if supervisor or workers:

                        live.append(
                            (run, supervisor)
                        )

                if details:

                    latest = latest_full_collection(
                        db,
                        catalogs,
                        job_id=(
                            selection["job_id"]
                            if selection
                            else None
                        ),
                    )

                    if latest:

                        recent = db.conn.execute(
                            """
                            SELECT state, stop
                            FROM oic_runs
                            WHERE prep = ?
                            ORDER BY created_at DESC
                            LIMIT 1
                            """,
                            (latest["id"],),
                        ).fetchone()

                        coverage = db.coverage(
                            latest["id"]
                        )

            try:

                with supervisor_lock():

                    locked = False

            except RuntimeError:

                locked = True

            return (
                latest,
                live,
                locked,
                recent,
                coverage,
            )

        finally:

            if db:
                db.close()

    # Load the operation selected before a shutdown.

    saved_selection = None
    selection_error = None

    try:

        saved_selection = load_selection()

    except RuntimeError as exc:

        selection_error = str(exc)

    latest, live, locked, recent, coverage = inspect(
        selection=saved_selection
    )

    if live:

        state = (
            "STOPPING"
            if any(run["stop"] for run, _ in live)
            else "RUNNING"
        )

    elif locked:

        state = "BUSY"

    elif recent:

        state = recent["state"]

    elif latest:

        state = latest["status"]

    elif saved_selection:

        state = "PREPARATION INTERRUPTED"

    else:

        state = "NOT FOUND"

    print("\nOIC / ALL COLLECTION LAUNCHER")

    print(
        "Latest full collection: "
        + (latest["id"][:12] if latest else "-")
    )

    print(f"Status: {state}")

    if saved_selection:

        print(
            f"START ALL Job: "
            f"{saved_selection['job_id']}"
        )

    if selection_error:

        print(f"WARNING: {selection_error}")

    if live:

        print(
            "Active run: "
            + ", ".join(
                run["id"][:12]
                for run, _ in live
            )
        )

    if coverage.get("planned"):

        print(
            f"Progress: "
            f"{coverage['covered']:,}/"
            f"{coverage['planned']:,} cells"
        )

    # --------------------------------------------------------
    # SELECT MODE
    # --------------------------------------------------------

    if auto_resume:

        choice = "1"

        print("AUTO RESUME")

    else:

        print(
            "\n[1] RESUME LATEST COLLECTION"
            "\n[2] START NEW COLLECTION"
            "\n[0] EXIT"
        )

        default = (
            "1"
            if latest or saved_selection or live or locked
            else "2"
        )

        while True:

            choice = (
                input(
                    f"Select option [{default}]: "
                ).strip()
                or default
            )

            if choice in ("0", "1", "2"):
                break

    if choice == "0":
        return None

    # --------------------------------------------------------
    # RESUME
    # --------------------------------------------------------

    if choice == "1":

        if selection_error:

            print(selection_error)
            return None

        saved_selection = load_selection()

        latest, live, locked, recent, coverage = inspect(
            selection=saved_selection
        )

        if live or locked:

            print(
                "Collection or preparation already active. "
                "No new process started."
            )

            return None

        if latest:

            if (
                auto_resume
                and recent
                and recent["state"] == "COMPLETED"
                and coverage.get("planned")
                and coverage.get("covered") == coverage["planned"]
            ):

                print(
                    "Latest full collection already completed."
                )

                return None

            return {
                "mode": "resume",
                "prep_id": latest["id"],
            }

        # A START NEW operation was saved, but its full plan
        # had not yet been created when the process stopped.
        #
        # Continue Catalog / Verification / Members using
        # the same job ID and configuration.

        if saved_selection:

            print(
                "RESUMING INTERRUPTED PREPARATION"
            )

            return saved_selection

        print(
            "No saved START ALL operation or full collection plan. "
            "Choose START NEW COLLECTION first."
        )

        return None

    # --------------------------------------------------------
    # START NEW
    # --------------------------------------------------------

    latest, live, locked, _, _ = inspect()

    if live or locked:

        print(
            "STOPPING PREVIOUS COLLECTION / "
            "Waiting for workers and Excel export..."
        )

        announced = False

        while live or locked:

            if live:

                db = OICDatabase(DB_PATH)

                try:

                    for run, supervisor in live:

                        current = db.run(
                            run["id"]
                        )

                        if (
                            not current
                            or current["state"] != "RUNNING"
                        ):
                            continue

                        if (
                            current["barrier"]
                            or not supervisor
                        ) and not current["stop"]:

                            db.stop(run["id"])

                            print(
                                f"STOP REQUESTED / "
                                f"{run['id'][:12]}"
                            )

                finally:

                    db.close()

            elif not announced:

                print(
                    "Waiting for active operation. "
                    "If preparing, press STOP in its Main Collector."
                )

                announced = True

            time.sleep(1)

            _, live, locked, _, _ = inspect(
                details=False
            )

    latest, _, _, _, _ = inspect()

    if latest:

        settings = normalize_settings(
            json.loads(
                latest["summary_json"]
            )["plan_settings"]
        )

    else:

        settings = plan_settings(4, 1, 20)

    settings.pop("scope", None)

    selection = {
        "mode": "new",
        "prep_id": None,
        "job_id": "ALL-" + uuid.uuid4().hex,
        "config": settings,
    }

    # Persist the selected operation before any preparation.
    # A sudden shutdown can no longer lose START NEW intent.

    with supervisor_lock():

        save_selection(selection)

    return selection


def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "OIC XMLA Collector "
            "/ Live Authentication Terminal UI"
        )
    )

    parser.add_argument("--collect-all", action="store_true",
                        help="Open Main Collector and automatically collect all available cubes")
    parser.add_argument("--resume", action="store_true",
                        help="Resume the latest full collection without the menu")

    parser.add_argument(
        "--job-designer",
        action="store_true",
    )

    parser.add_argument(
        "--jobs-file",
        default=str(JOB_LIST_PATH),
    )

    parser.add_argument("--edit-job")

    parser.add_argument(
        "--designer",
        action="store_true",
        help="Open the dedicated Textual query designer",
    )

    parser.add_argument(
        "--selection-file",
        type=str,
        default="output/applied_queries.json",
    )

    parser.add_argument(
        "--category",
        choices=list(PROFILES),
        default="MV",
    )

    parser.add_argument(
        "--cli",
        action="store_true",
        help=(
            "Open interactive Terminal UI "
            "(same as running without arguments)"
        ),
    )

    parser.add_argument(
        "--headless",
        action="store_true",
        help="Run collection without Terminal UI",
    )

    parser.add_argument(
        "--test-only",
        action="store_true",
        help=(
            "Run a headless XMLA API test "
            "without exporting Excel"
        ),
    )

    parser.add_argument(
        "--codes",
        nargs="+",
        choices=list(PROFILES),
        default=list(PROFILES),
        help="Selected insurance categories",
    )

    parser.add_argument(
        "--timeout",
        type=int,
        default=DEFAULT_TIMEOUT,
        help="XMLA read timeout in seconds",
    )

    parser.add_argument(
        "--retries",
        type=int,
        default=DEFAULT_RETRIES,
        help="Maximum XMLA request attempts",
    )

    args = parser.parse_args()

    if args.timeout < 1 or args.retries < 1:
        parser.error(
            "--timeout and --retries must be positive"
        )

    if args.resume and not args.collect_all:
        parser.error("--resume requires --collect-all")

    if args.collect_all and (args.designer or args.job_designer or args.headless or args.test_only):
        parser.error("--collect-all requires the Main Collector")

    if args.headless or args.test_only:
        return run_headless(args)

    try:
        if args.collect_all:
            args.collect_all_selection = select_collect_all_mode(auto_resume=args.resume)
            if args.collect_all_selection is None:
                return 0
        # Launch independent AUTO AUTH window only
        # when starting the Main Collector.
        #
        # No duplicate launch from Query Designer,
        # Job Designer, Headless or Test Only modes.

        if not args.designer and not args.job_designer:
            from oic_all_dim import schedule_config
            schedule_config()
            launch_auto_auth()

        launch_terminal_ui(args)

        return 0

    except RuntimeError as exc:
        print(
            f"ERROR: {exc}",
            file=sys.stderr,
        )
        return 1

    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    sys.exit(main())
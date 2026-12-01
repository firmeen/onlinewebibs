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

def _shared_all_collection_worker(self,jobs,catalogs):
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
                latest={j["job_id"]:j for j in read_applied_jobs(getattr(self,"job_path",JOB_LIST_PATH))["jobs"]}
                if any(latest.get(job["job_id"])!=job for job in jobs):
                    raise RuntimeError("Job queue changed; start again")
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
                    result=run_extraction(db,prep_id=prep,catalogs=catalogs,stop_event=self.stop_event,
                        on_progress=lambda snapshot:self.call_from_thread(self.all_collection_progress,snapshot))
                    active=bool(db.active_runs())
                    summary=json.loads(db.get_preparation(prep)["summary_json"])
                    export=summary.get("excel_export",{})
                    state="STOPPING" if active else "STOPPED" if self.stop_event.is_set() else "PARTIAL" if result else "COMPLETED"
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

def _shared_prepare_pending_jobs_worker(self,pending,catalogs):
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
                latest={j["job_id"]:j for j in read_applied_jobs(getattr(self,"job_path",JOB_LIST_PATH))["jobs"]}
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
                        with applied_list_write_lock(getattr(self,"job_path",JOB_LIST_PATH)):
                            data=read_applied_jobs(getattr(self,"job_path",JOB_LIST_PATH))
                            item=next((j for j in data["jobs"] if j["job_id"]==jid),None)
                            if not item or item["config"]!=job["config"] or item["status"]!="PENDING":
                                raise RuntimeError(f"{jid} changed during preparation")
                            item.update(changes)
                            item["updated_at"]=datetime.now(timezone.utc).isoformat()
                            save_applied_jobs(getattr(self,"job_path",JOB_LIST_PATH),data)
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

def _shared_export_catalog_worker(self,catalogs):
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

def _shared_prepare_dimensions_worker(self, catalogs, cookie, token, mode="members") -> None:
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

def _shared_catalog_workflow_worker(self,mode,cookie,token):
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


# OpenTUI process protocol. Collection algorithms remain in the existing modules.
UI_PROTOCOL_VERSION = 1
UI_ENTRY_PATH = BASE_DIR / "oic_ui.tsx"
UI_COMMAND_MAX_BYTES = 262144
UI_MESSAGE_MAX_BYTES = 16777216
YEAR_LABELS = {"FY":"ปีบัญชี","UY":"ปีรับประกัน","AY":"ปีอุบัติเหตุ"}


def ui_revision(path):
    try:
        return hashlib.sha256(Path(path).read_bytes()).hexdigest()
    except FileNotFoundError:
        return "missing"


def ui_digest(value):
    return hashlib.sha256(json.dumps(value,ensure_ascii=False,sort_keys=True,default=str).encode()).hexdigest()


def ui_safe_text(value):
    text=str(value)
    try:
        env=read_env()
    except OSError:
        env={}
    for key in ("OIC_BEARER_TOKEN","OIC_COOKIE","USER","PASSWORD"):
        secret=env.get(key)
        if secret and len(secret)>=4:
            text=text.replace(secret,"[redacted]")
    text=re.sub(r"(?i)Bearer\s+[A-Za-z0-9_.+/=-]+","Bearer [redacted]",text)
    text=re.sub(r"eyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+","[redacted JWT]",text)
    return re.sub(r"[\x00-\x08\x0b-\x1f\x7f]"," ",text)[:2000]


class UIError(ValueError):
    def __init__(self,code,message,details=None):
        super().__init__(message)
        self.code=code
        self.details=details


def ui_query_config(draft):
    code,kind=draft["category"],draft["year_type"]
    if code not in QUERY_PROFILES or kind not in CUBE_TYPES:
        raise UIError("INVALID_CONFIG","Invalid cube")
    catalog=load_catalog(code,kind)
    if draft.get("catalog_revision")!=ui_digest(catalog):
        raise UIError("STALE_REVISION","Catalog changed; reload fields")
    if cube_status(code,kind)["status"]=="NOT_AVAILABLE":
        raise UIError("CUBE_UNAVAILABLE","Cube is not available")
    fields={f["id"]:f for f in catalog["fields"]}
    selections={a:list(draft[k]) for a,k in (("x","rows"),("y","columns"),("measures","measures"))}
    selected=[]
    for axis,ids in selections.items():
        for fid in ids:
            field=fields.get(fid)
            if not field or field.get("status") not in ("MAPPED","VERIFIED") or not field.get("mdx"):
                raise UIError("FIELD_NOT_SELECTABLE","Selected field is not executable")
            if field["type"]!=("MEASURE" if axis=="measures" else "DIMENSION"):
                raise UIError("FIELD_NOT_SELECTABLE","Field type mismatch")
            selected.append({k:field[k] for k in ("id","mdx","caption","type","status")})
    profile=cube_profile(code,kind)
    config=dict(schema_version=SCHEMA_VERSION,code=code,cube_type=kind,cube=profile["cube"],
                catalog=profile["catalog"],selection_ids=selections,selected_fields=selected,filters=[],
                workers=ui_int(draft["workers"]),x_chunk=ui_int(draft["x_chunk"]),y_chunk=ui_int(draft["y_chunk"]),
                timeout=60,delay=1.0)
    config.update({a:[fields[f]["mdx"] for f in ids] for a,ids in selections.items()})
    if len({x.casefold() for x in config["x"]+config["y"]})!=len(config["x"]+config["y"]) or len({x.casefold() for x in config["measures"]})!=len(config["measures"]):
        raise UIError("INVALID_CONFIG","Duplicate mapping")
    return validate_query(config,catalog)


def ui_int(value):
    if type(value) is int:
        return value
    if not isinstance(value,str) or not re.fullmatch(r"[0-9]+",value):
        raise UIError("INVALID_CONFIG","Expected a whole number")
    return int(value)


def ui_job_config(config,catalogs):
    from oic_all_dim_prepare import plan_settings
    result=plan_settings(ui_int(config["workers"]),ui_int(config["years_per_request"]),
        ui_int(config["members_per_request"]),ui_int(config["timeout"]),float(config["delay"]),config["scope"])
    if not result.get("scope") or any(k not in catalogs or catalogs[k][0]["availability"]!="AVAILABLE" for k in result["scope"]):
        raise UIError("CUBE_UNAVAILABLE","Select available cubes")
    return result


class OICBackend:
    """One coordinator per terminal. Shared worker functions are also used by legacy UI."""
    def __init__(self,args,emit):
        self.args=args
        self.emit=emit
        self.mode="job" if args.job_designer else "query" if args.designer else "main"
        self.query_path=(BASE_DIR/args.selection_file).resolve()
        self.job_path=Path(args.jobs_file).resolve()
        self.stop_event=threading.Event()
        self.shutdown_event=threading.Event()
        self.lock=threading.RLock()
        self.operation_thread=None
        self.operation_id=None
        self.operation_kind="NONE"
        self.progress={}
        self.result=None
        self.active_job_id=None
        self.active_run=None
        self.batch_process=None
        self.catalog_snapshot={}
        self.member_inventory={}
        self.last_auth=None
        self.last_lists=None
        self.last_job_poll=0
        self.confirmations={}
        self.last_progress=0
        self.last_validation=0
        self.external=None

    def info(self,message,*unused):
        self.emit("activity.append",{"message":ui_safe_text(message)})

    def call_from_thread(self,callback,*args):
        # Shared worker orchestration requires a callback, not a Textual widget.
        return callback(*args)

    def auth(self):
        from oic_all_dim import auth_status,jwt_exp,credential_values
        cookie,token=credential_values()
        status=auth_status()
        jwt=jwt_info(token)
        payload=decode_jwt_payload(token) if token else {}
        valid_cookie=status.get("cookie_status")=="VALID" and status.get("expires")==jwt_exp(token)
        return dict(jwt=dict(status=jwt["status"],issued=jwt["issued"],expires=jwt["expires"],
            lifetime=jwt["lifetime"],expires_at=jwt["exp"] or None,issued_at=payload.get("iat"),
            refresh_count=status.get("refresh_count",0),last_refresh_at=status.get("last_refresh")),
            cookie=dict(status="VALID" if valid_cookie else "MISSING" if not cookie else
                status.get("cookie_status","NOT CHECKED") if status.get("cookie_status")!="VALID" else "NOT CHECKED",
                configured=bool(cookie),last_check_at=status.get("last_check"),expiry_type="SERVER_CONTROLLED"),
            auth=dict(state=status.get("state","IDLE"),relogin_count=status.get("relogin_count",0),
                attempts=status.get("relogin_attempts",0),failures=status.get("relogin_failures",0),
                last_login_at=status.get("last_login"),next_retry_at=status.get("next_retry_at"),
                last_failure=ui_safe_text(status.get("last_failure_reason",""))),
            credentials_revision=ui_revision(ENV_PATH),output_dir=read_env().get("OIC_OUTPUT_DIR","output"))

    def reload_catalogs(self):
        from oic_all_dim_prepare import load_all_catalogs,inventory_summary
        import sqlite3
        self.catalog_snapshot=load_all_catalogs()
        if self.mode!="main":
            return self.overview()
        path=BASE_DIR/"output"/"oic_all_dim"/"oic.db"
        try:
            if path.is_file():
                conn=sqlite3.connect(path.resolve().as_uri()+"?mode=ro",uri=True,timeout=2)
                try:
                    conn.row_factory=sqlite3.Row
                    conn.execute("BEGIN")
                    inv=inventory_summary(conn,self.catalog_snapshot)
                finally:
                    conn.close()
            else:
                inv=inventory_summary(None,self.catalog_snapshot)
            self.member_inventory=inv
        except Exception:
            self.member_inventory={**self.member_inventory,"error":"Inventory summary unavailable; retry"}
        return self.overview()

    def overview(self):
        rows=[]
        for key,(profile,catalog,fields) in self.catalog_snapshot.items():
            code,kind=key.split("/")
            inventory=self.member_inventory.get("cubes",{}).get(key,{})
            states=list(inventory.get("hierarchies",{}).values())
            expected=[v.get("expected") for v in states]
            total=inventory.get("total")
            complete=sum(v["status"] in ("COMPLETE","EMPTY") for v in states)
            rows.append(dict(key=key,category=code,category_label=QUERY_PROFILES[code]["name"],
                year_type=kind,year_label=YEAR_LABELS[kind],availability=profile["availability"],
                catalog_ready=bool(catalog.get("web_scope_ready")),
                fields=catalog_verification_summary(catalog) if catalog.get("web_scope_ready") else None,
                inventory=dict(hierarchies_total=total,hierarchies_complete=complete if total is not None else None,
                    hierarchies_counted=sum(v is not None for v in expected),
                    hierarchies_partial=sum(v["status"]=="PARTIAL" for v in states),
                    hierarchies_failed=sum(v["status"]=="FAILED" for v in states),
                    members_saved=sum(v["saved"] for v in states) if total is not None else None,
                    members_expected=sum(expected) if expected and len(expected)==total and all(v is not None for v in expected) else None,
                    source_preparation=inventory.get("source_preparation"),unresolved_views=inventory.get("unresolved_views"),
                    unresolved_measures=inventory.get("unresolved_measures"))))
        return dict(cubes=rows,inventory_error=self.member_inventory.get("error"))

    def lists(self):
        qr=ui_revision(self.query_path)
        jr=ui_revision(self.job_path)
        q,_=read_applied_queries(self.query_path)
        j=read_applied_jobs(self.job_path)
        if qr!=ui_revision(self.query_path) or jr!=ui_revision(self.job_path):
            raise UIError("STALE_REVISION","Saved lists changed during read; retry")
        states=job_statuses(j["jobs"]) if self.mode=="main" else {}
        return dict(queries=[dict(id=x["query_id"],config=x["query"]) for x in q["queries"]],
            jobs=[dict(x,id=x["job_id"],live_status=states.get(x["job_id"],x["status"]),error=ui_safe_text(x["error"]) if x.get("error") else None) for x in j["jobs"]],
            query_revision=qr,job_revision=jr)

    def operation(self):
        if not self.operation_id and self.external:
            return dict(id=None,kind="EXTERNAL_COLLECTION",progress=self.external,busy=True,last_result=self.result,can_force_stop=False)
        return dict(id=self.operation_id,kind=self.operation_kind,progress=self.progress,
                    busy=bool(self.operation_id),last_result=self.result,
                    can_force_stop=bool(self.active_run))

    def snapshot(self):
        return dict(auth=self.auth(),overview=self.overview(),**self.lists(),operation=self.operation())

    def external_activity(self):
        import sqlite3
        from oic_all_dim import process_alive,collection_snapshot,DB_PATH
        if DB_PATH.is_file():
            conn=sqlite3.connect(DB_PATH.resolve().as_uri()+"?mode=ro",uri=True,timeout=2)
            conn.row_factory=sqlite3.Row
            try:
                exists=conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='oic_runs'").fetchone()
                if exists:
                    for run in conn.execute("SELECT * FROM oic_runs WHERE state='RUNNING'"):
                        alive=process_alive(run["supervisor_pid"],run["supervisor_created"])
                        if not alive:
                            alive=any(process_alive(w["pid"],w["created"]) for w in conn.execute("SELECT * FROM oic_workers WHERE run=?",(run["id"],)))
                        if alive:
                            snap=collection_snapshot(conn,run["id"])
                            t=snap["totals"]
                            return dict(state="STOPPING" if run["stop"] else "RUNNING",message="Existing collection belongs to another process; stop it there.",
                                cells_covered=t["covered"],cells_planned=t["planned"],jobs_done=t["jobs_done"],jobs_total=t["jobs"],
                                failed=t["failed"],splits=t["splits"],requests_running=t["running"],workers=run["workers"])
            finally:
                conn.close()
        try:
            self.assert_no_external_batch()
        except UIError:
            return dict(state="RUNNING",message="Existing custom query batch belongs to another process; stop it there.")
        return None

    def adopt_legacy(self):
        if self.mode!="main" or self.job_path.exists():
            return
        from oic_all_dim import supervisor_lock
        try:
            with supervisor_lock(),applied_list_write_lock(self.job_path):
                if self.job_path.exists():
                    return
                self.assert_no_external_batch()
                data=read_applied_jobs(self.job_path)
                candidates=legacy_plan_candidates(self.catalog_snapshot,data["jobs"])
                if len(candidates)==1:
                    prep,config,original=candidates[0]
                    jid=adopt_job_reference(data,prep,config,original)
                    save_applied_jobs(self.job_path,data)
                    self.info(f"Existing preparation adopted as {jid}; checkpoint retained")
        except Exception as exc:
            self.info("Existing plan not adopted: "+ui_safe_text(exc))

    def assert_idle(self):
        if self.shutdown_event.is_set() or self.operation_id or (self.operation_thread and self.operation_thread.is_alive()):
            raise UIError("BUSY","An operation is active")
        if self.external_activity():
            raise UIError("BUSY","An existing collection is active in another process")

    def assert_no_external_batch(self):
        import psutil
        root=resolve_output_path(read_env().get("OIC_OUTPUT_DIR","output")).resolve()/"Runs"
        for path in root.glob("*/batch_manifest.json"):
            try:
                m=json.loads(path.read_text(encoding="utf-8"))
                if m.get("status") in ("RUNNING","STARTING","STOPPING") and m.get("pid") and psutil.pid_exists(int(m["pid"])):
                    raise UIError("BUSY","An existing custom query batch is active")
            except (OSError,ValueError,TypeError) as exc:
                if isinstance(exc,UIError):
                    raise

    def start_operation(self,kind,target,*args):
        with self.lock:
            self.assert_idle()
            self.operation_id=uuid.uuid4().hex
            oid=self.operation_id
            self.operation_kind=kind
            self.stop_event.clear()
            self.progress={"state":"STARTING"}
            self.result=None
            self.active_job_id=None
            self.emit("operation.started",self.operation())
            def run():
                try:
                    value=target(*args)
                    if self.result is None:
                        self.result={"state":"STOPPED" if self.stop_event.is_set() else "COMPLETED","result":value}
                except Exception as exc:
                    self.result={"state":"STOPPED" if self.stop_event.is_set() else "FAILED","error":ui_safe_text(exc)}
                finally:
                    with self.lock:
                        self.active_job_id=None
                    try:
                        self.emit("catalog.updated",self.reload_catalogs())
                        self.emit("job.list_changed",self.lists())
                    except Exception as exc:
                        self.info(exc)
                    finally:
                        with self.lock:
                            self.operation_id=None
                            self.operation_kind="NONE"
                            self.emit("operation.finished",self.operation())
            self.operation_thread=threading.Thread(target=run,name="oic-"+kind,daemon=False)
            self.operation_thread.start()
            return {"operation_id":oid,"kind":kind,"phase":"STARTING"}

    def report(self,**data):
        self.progress=data
        now=time.monotonic()
        if now-self.last_progress>=.25:
            self.last_progress=now
            self.emit("operation.progress",self.operation())

    def job_operation_started(self,jid,state):
        self.active_job_id=jid
        self.report(state=state,job_id=jid)

    def all_collection_progress(self,snapshot):
        if not snapshot:
            return
        run,t=snapshot["run"],snapshot["totals"]
        elapsed=max(0,time.time()-run["created_at"])
        speed=t.get("run_cells",0)/elapsed if elapsed else 0
        state="STOPPING" if self.stop_event.is_set() or run["stop"] else run["state"]
        export=t.get("excel_export",{})
        if export.get("status")=="EXPORTING":
            state="EXPORTING"
        self.report(state=state,job_id=self.active_job_id,cells_covered=t["covered"],cells_planned=t["planned"],
            jobs_done=t["jobs_done"],jobs_total=t["jobs"],failed=t["failed"],splits=t["splits"],
            requests_running=t["running"],workers=run["workers"],speed=speed,
            eta=max(0,t["planned"]-t["covered"])/speed if speed and state=="RUNNING" else None,export=export)

    def all_collection_finished(self,outcomes,total,error):
        states=[v[1] for v in outcomes]
        state="STOPPING" if "STOPPING" in states else "FAILED" if error else "STOPPED" if self.stop_event.is_set() else "COMPLETED" if len(states)==total and all(v=="COMPLETED" for v in states) else "PARTIAL"
        self.result=dict(state=state,outcomes=outcomes,total=total,error=ui_safe_text(error) if error else None)
        if state=="STOPPING":
            self.external=self.external_activity()

    def prepare_progress(self,event,data):
        # Never forward auth_credentials or raw engine payloads.
        if event=="preparation_created":
            self.emit("preparation.created",{"job_id":data.get("job_id"),"preparation_id":data.get("preparation_id")})
        safe={k:v for k,v in data.items() if k in ("phase","cube","status","current","total","done","count","job_id") and isinstance(v,(str,int,float,bool))}
        self.report(state=event,job_id=self.active_job_id,**{k:v for k,v in safe.items() if k not in ("job_id",)})
    
    def poll_jobs(self,*unused):
        self.emit("job.list_changed",self.lists())

    def pending_jobs_finished(self,completed,errors,stopped,total):
        self.result=dict(state="STOPPED" if stopped else "PARTIAL" if errors else "COMPLETED",
                         completed=completed,total=total,errors=[ui_safe_text(e) for e in errors])

    def prepare_finished(self,result,error,failed=False):
        self.result=dict(state="STOPPED" if self.stop_event.is_set() else "FAILED" if failed or result else "COMPLETED",error=ui_safe_text(error) if error else None)

    def catalog_export_progress(self,message):
        self.report(state="EXPORTING",message=ui_safe_text(message))

    def export_catalog_finished(self,result,error):
        self.result=dict(state="STOPPED" if self.stop_event.is_set() else "FAILED" if error else "COMPLETED",result=result,error=ui_safe_text(error) if error else None)

    def catalog_phase(self,phase,key):
        self.report(state=phase,cube=key)

    def catalog_field_progress(self,key,n,total):
        self.report(state="VERIFYING",cube=key,current=n,total=total)

    def catalog_discovery_event(self,code,kind,catalog,error):
        self.info(f"{code}/{kind} | "+(ui_safe_text(error) if error else "Catalog updated"))

    def collection_auth_updated(self,*unused):
        self.emit("auth.updated",self.auth())

    def catalog_refresh_finished(self,snapshot,mode,errors):
        if snapshot is not None:
            self.catalog_snapshot=snapshot
        self.result=dict(state="STOPPED" if self.stop_event.is_set() else "PARTIAL" if errors else "COMPLETED",errors=[ui_safe_text(e) for e in errors])

    def catalog_workflow(self,mode,cube=None):
        from oic_all_dim import supervisor_lock,ensure_shared_auth,recover_session,needs_auth_recovery
        if cube is None:
            with supervisor_lock():
                _shared_catalog_workflow_worker(self,mode,"","")
            if mode=="all" and self.result and self.result["state"]=="COMPLETED":
                _shared_prepare_dimensions_worker(self,self.catalog_snapshot,"","","members")
            return
        code,kind=cube.split("/")
        with supervisor_lock():
            cookie,token=ensure_shared_auth(code,self.stop_event.is_set)
            while not self.stop_event.is_set():
                try:
                    if mode=="catalog":
                        discover_fields(code,token,cookie,cube_type=kind)
                    else:
                        from oic_verify_fields import OICClient,verify_saved_catalog
                        client=OICClient(cookie,token)
                        client.shared_auth=True
                        client.auth_stop=self.stop_event.is_set
                        try:
                            verify_saved_catalog(client,code,kind,load_web_catalog(code,kind),stop=self.stop_event.is_set)
                        finally:
                            client.close()
                    break
                except Exception as exc:
                    if not needs_auth_recovery(exc,token):
                        raise
                    cookie,token=recover_session(self.stop_event.is_set)
        self.emit("catalog.fields_changed",{"cube":cube})

    def verify_one(self,cube,fid):
        from oic_all_dim import supervisor_lock,ensure_shared_auth,needs_auth_recovery,recover_session
        code,kind=cube.split("/")
        with supervisor_lock():
            cookie,token=ensure_shared_auth(code,self.stop_event.is_set)
            while not self.stop_event.is_set():
                try:
                    verify_field(code,kind,fid,token,cookie)
                    break
                except Exception as exc:
                    if not needs_auth_recovery(exc,token):
                        raise
                    cookie,token=recover_session(self.stop_event.is_set)
        self.emit("catalog.fields_changed",{"cube":cube})

    def fields(self,cube,cursor=0,limit=500):
        code,kind=cube.split("/")
        catalog=load_catalog(code,kind)
        all_fields=catalog["fields"]
        mapped={(f["type"],str(f.get("mdx","")).casefold()) for f in all_fields if f.get("source")=="GETSTRUCTURE" and f.get("status") in ("MAPPED","VERIFIED") and f.get("mdx")}
        rows=[]
        for f in sorted(all_fields,key=lambda x:x.get("source")=="XMLA_DISCOVER"):
            key=(f["type"],str(f.get("mdx","")).casefold())
            if f.get("source")=="XMLA_DISCOVER" and f.get("mdx"):
                if key in mapped:
                    continue
                mapped.add(key)
            rows.append(dict(id=f["id"],caption=f.get("caption") or f.get("display") or f["id"],
                type=f["type"],group=f.get("group_dimension") or f.get("dimension") or f["type"],
                folder=f.get("dimension") or "",status=f.get("status","UNKNOWN"),source=f.get("source"),
                mapping_key=str(f.get("mdx") or "").casefold(),mdx=f.get("mdx"),mapping_reason=f.get("mapping_reason"),
                selectable=bool(f.get("mdx") and f.get("status") in ("MAPPED","VERIFIED"))))
        cursor=int(cursor or 0)
        limit=min(500,max(1,int(limit)))
        return dict(cube=cube,catalog_revision=ui_digest(catalog),summary=catalog_verification_summary(catalog),
            availability=cube_status(code,kind)["status"],fields=rows[cursor:cursor+limit],
            next_cursor=cursor+limit if cursor+limit<len(rows) else None,year_hierarchy=cube_profile(code,kind).get("year"))

    def query_initial(self):
        doc,_=read_applied_queries(self.query_path)
        draft=dict(category=self.args.category,year_type="FY",rows=[],columns=[],measures=[],workers=4,x_chunk=1,y_chunk=20)
        if doc["queries"]:
            old=doc["queries"][-1]["query"]
            ids=old.get("selection_ids",{})
            draft.update(category=old["code"],year_type=old.get("cube_type","FY"),rows=ids.get("x",[]),
                columns=ids.get("y",[]),measures=ids.get("measures",[]),workers=old["workers"],x_chunk=old["x_chunk"],y_chunk=old["y_chunk"])
        return dict(draft=draft,revision=ui_revision(self.query_path),cubes=self.overview()["cubes"])

    def check_revision(self,path,revision):
        if ui_revision(path)!=revision:
            raise UIError("STALE_REVISION","Saved list changed; reload before applying")

    def confirm(self,key,identity,token,message,details):
        saved=self.confirmations.pop(token,None) if token else None
        if saved and saved[:2]==(key,identity) and time.monotonic()<=saved[2]:
            return
        nonce=uuid.uuid4().hex
        self.confirmations.clear()
        self.confirmations[nonce]=(key,identity,time.monotonic()+(8 if key=="CONFIRM_FORCE_STOP" else 120))
        raise UIError(key,message,{**details,"confirmation":nonce})

    def apply_query(self,p):
        from oic_parallel_collector import build_selected_task_plan
        from oic_all_dim import supervisor_lock
        self.assert_idle()
        with supervisor_lock(),applied_list_write_lock(self.query_path):
            self.assert_no_external_batch()
            self.check_revision(self.query_path,p["revision"])
            config=ui_query_config(p["draft"])
            fingerprint=applied_query_identity(config)
            doc,legacy=read_applied_queries(self.query_path)
            duplicate=next((q for q in doc["queries"] if applied_query_identity(q["query"])==fingerprint),None)
            if duplicate:
                self.confirm("DUPLICATE_QUERY",ui_digest([p["revision"],config]),p.get("confirmation"),
                    "คำขอซ้ำ "+duplicate["query_id"],{"id":duplicate["query_id"]})
            seq=int(doc["next_query_sequence"])
            existing={q["query_id"] for q in doc["queries"]}
            while f"Q{seq:03d}" in existing:
                seq+=1
            qid=f"Q{seq:03d}"
            config["query_id"]=qid
            plan=build_selected_task_plan(config)
            doc["queries"].append(dict(query_id=qid,query=config,task_plan=plan,applied_at=datetime.now(timezone.utc).isoformat()))
            doc["next_query_sequence"]=seq+1
            save_applied_queries(self.query_path,doc,backup_legacy=legacy)
        return dict(query_id=qid,revision=ui_revision(self.query_path),worker_allocations=len(plan["assignments"]))

    def job_initial(self):
        from oic_all_dim_prepare import plan_settings
        doc=read_applied_jobs(self.job_path)
        original=next((j for j in doc["jobs"] if j["job_id"]==self.args.edit_job),None)
        if self.args.edit_job and not original:
            raise UIError("STALE_REVISION","Job no longer exists")
        available=[k for k,(p,_,_) in self.catalog_snapshot.items() if p["availability"]=="AVAILABLE"]
        defaults=dict(plan_settings(),scope=available)
        config=dict(original["config"]) if original else defaults
        if not config.get("scope"):
            config["scope"]=available
        plans=[] if original else [dict(preparation_id=pid,config=cfg,job_id=jid) for pid,cfg,jid in legacy_plan_candidates(self.catalog_snapshot,doc["jobs"])]
        return dict(defaults=defaults,initial_config=config,original_job=original,scope_locked=bool(original and original["status"]=="READY" and original.get("preparation_id")),
                    revision=ui_revision(self.job_path),available_cubes=self.overview()["cubes"],adoptable_plans=plans)

    def apply_job(self,p):
        from oic_all_dim import supervisor_lock
        from oic_all_dim_prepare import load_all_catalogs
        self.assert_idle()
        with supervisor_lock(),applied_list_write_lock(self.job_path):
            self.assert_no_external_batch()
            self.check_revision(self.job_path,p["revision"])
            self.catalog_snapshot=load_all_catalogs()
            config=ui_job_config(p["config"],self.catalog_snapshot)
            doc=read_applied_jobs(self.job_path)
            jid=p.get("edit_id")
            old=next((j for j in doc["jobs"] if j["job_id"]==jid),None)
            if jid and not old:
                raise UIError("STALE_REVISION","Job no longer exists")
            available=[k for k,(v,_,_) in self.catalog_snapshot.items() if v["availability"]=="AVAILABLE"]
            if old and old["status"]=="READY" and old.get("preparation_id") and set(old["config"].get("scope") or available)!=set(config["scope"]):
                raise UIError("SCOPE_CHANGED","Prepared scope cannot change")
            if any(j["job_id"]!=jid and job_config_identity(j["config"])==job_config_identity(config) for j in doc["jobs"]):
                raise UIError("DUPLICATE_JOB","Duplicate job configuration")
            overlap=[j["job_id"] for j in doc["jobs"] if j["job_id"]!=jid and set(j["config"].get("scope") or available)&set(config["scope"])]
            if overlap and (not old or old["config"]!=config):
                self.confirm("SCOPE_OVERLAP",ui_digest([p["revision"],jid,config]),p.get("confirmation"),
                    "ขอบเขตซ้ำ "+", ".join(overlap)+" อาจเก็บข้อมูลซ้ำ",{"jobs":overlap})
            now=datetime.now(timezone.utc).isoformat()
            if old:
                if old["config"]!=config or job_has_failed(old.get("preparation_id")):
                    old.update(config=config,status="PENDING",updated_at=now,error=None)
                    save_applied_jobs(self.job_path,doc)
            else:
                jid=next_job_id(doc)
                doc["jobs"].append(dict(job_id=jid,config=config,status="PENDING",preparation_id=None,created_at=now,updated_at=now,error=None))
                save_applied_jobs(self.job_path,doc)
        return dict(job_id=jid,revision=ui_revision(self.job_path))

    def adopt(self,p):
        from oic_all_dim import supervisor_lock
        self.assert_idle()
        with supervisor_lock(),applied_list_write_lock(self.job_path):
            self.assert_no_external_batch()
            self.check_revision(self.job_path,p["revision"])
            doc=read_applied_jobs(self.job_path)
            candidates={pid:(cfg,jid) for pid,cfg,jid in legacy_plan_candidates(self.catalog_snapshot,doc["jobs"])}
            pid=p["preparation_id"]
            if pid not in candidates:
                raise UIError("STALE_REVISION","Saved plan is no longer available")
            jid=adopt_job_reference(doc,pid,*candidates[pid])
            save_applied_jobs(self.job_path,doc)
        return dict(job_id=jid,revision=ui_revision(self.job_path))

    def manage(self,p,job):
        from oic_all_dim import supervisor_lock
        self.assert_idle()
        path=self.job_path if job else self.query_path
        with supervisor_lock(),applied_list_write_lock(path):
            self.assert_no_external_batch()
            self.check_revision(path,p["revision"])
            doc,legacy=(read_applied_jobs(path),False) if job else read_applied_queries(path)
            entries=doc["jobs" if job else "queries"]
            key="job_id" if job else "query_id"
            idx=next(i for i,v in enumerate(entries) if v[key]==p["id"])
            action=p["action"]
            if action=="remove":
                entries.pop(idx)
            elif action in ("up","down"):
                group=[i for i,v in enumerate(entries) if not job or v["status"]==entries[idx]["status"]]
                offset=group.index(idx)+(-1 if action=="up" else 1)
                if 0<=offset<len(group):
                    other=group[offset]
                    entries[idx],entries[other]=entries[other],entries[idx]
            else:
                raise UIError("INVALID_PAYLOAD","Unknown list action")
            if job:
                save_applied_jobs(path,doc)
            else:
                save_applied_queries(path,doc,backup_legacy=legacy)
        return self.lists()

    def batch(self,qid=None):
        from oic_all_dim import supervisor_lock
        from oic_parallel_collector import write_json
        with supervisor_lock():
            self.assert_no_external_batch()
            root=resolve_output_path(read_env().get("OIC_OUTPUT_DIR","output")).resolve()
            if qid:
                path=None
                for candidate in sorted((root/"Runs").glob("*"),reverse=True):
                    try:
                        cfg=json.loads((candidate/"batch_config.json").read_text(encoding="utf-8"))
                    except (OSError,ValueError):
                        continue
                    if any(q.get("query_id")==qid for q in cfg.get("queries",[])):
                        path=candidate
                        break
                if path is None:
                    raise UIError("INVALID_CONFIG","No saved batch for this query")
                manifest=path/"batch_manifest.json"
                if manifest.is_file() and json.loads(manifest.read_text(encoding="utf-8")).get("status")=="COMPLETED":
                    raise UIError("INVALID_CONFIG","Saved batch already completed")
                for flag in ("stop.flag","force_stop.flag"):
                    (path/flag).unlink(missing_ok=True)
            else:
                doc,_=read_applied_queries(self.query_path)
                if not doc["queries"]:
                    raise UIError("INVALID_CONFIG","No applied queries")
                run_id=datetime.now().strftime("%Y%m%d_%H%M%S")+"_"+uuid.uuid4().hex[:6]
                path=root/"Runs"/run_id
                path.mkdir(parents=True,exist_ok=False)
                entries=[]
                for item in doc["queries"]:
                    config=dict(validate_query(item["query"]))
                    plan=dict(item["task_plan"])
                    if plan.get("query_hash")!=query_hash(config):
                        raise ValueError("Query changed after APPLY")
                    config.update(run_id=run_id,created_at=datetime.now(timezone.utc).isoformat(),output_root=str(root))
                    qdir=path/item["query_id"]
                    qdir.mkdir()
                    write_json(qdir/"query_config.json",config)
                    write_json(qdir/"task_plan.json",plan)
                    entries.append(dict(query_id=item["query_id"],code=config["code"],cube_type=config.get("cube_type","FY"),cube=config["cube"],workers=config["workers"],status="PENDING"))
                write_json(path/"batch_config.json",dict(run_id=run_id,output_root=str(root),created_at=datetime.now(timezone.utc).isoformat(),queries=entries))
            if self.stop_event.is_set():
                return
            with (path/"batch.log").open("a",encoding="utf-8") as handle:
                self.batch_process=subprocess.Popen([sys.executable,str(BASE_DIR/"oic_parallel_collector.py"),"--batch-run",str(path)],cwd=BASE_DIR,
                    stdin=subprocess.DEVNULL,stdout=handle,stderr=subprocess.STDOUT,creationflags=getattr(subprocess,"CREATE_NO_WINDOW",0))
            self.active_run=path
            manifest={}
            try:
                while self.batch_process.poll() is None:
                    if self.stop_event.is_set():
                        (path/"stop.flag").touch()
                    try:
                        manifest=json.loads((path/"batch_manifest.json").read_text(encoding="utf-8"))
                    except (OSError,ValueError):
                        pass
                    items=manifest.get("queries",[])
                    self.report(state=manifest.get("status","STARTING"),message=path.name,queries=items,
                                current=sum(q.get("status")=="COMPLETED" for q in items),total=len(items))
                    time.sleep(.5)
                try:
                    manifest=json.loads((path/"batch_manifest.json").read_text(encoding="utf-8"))
                except (OSError,ValueError):
                    manifest={}
                state=manifest.get("status","FAILED")
                self.result=dict(state=state if state in ("COMPLETED","PARTIAL","FAILED","STOPPED") else "FAILED",path=str(path))
            finally:
                self.active_run=None
                self.batch_process=None

    def stop(self,oid):
        if oid!=self.operation_id or not oid:
            raise UIError("STALE_REVISION","Operation changed")
        self.stop_event.set()
        if self.active_run:
            (self.active_run/"stop.flag").touch()
        return {"accepted":True}

    def save_credentials(self,p):
        from oic_all_dim import supervisor_lock,authentication_lock
        self.assert_idle()
        with supervisor_lock(),authentication_lock():
            self.assert_no_external_batch()
            self.check_revision(ENV_PATH,p["revision"])
            changes=p["changes"]
            updates={}
            for k,key,fn in (("token","OIC_BEARER_TOKEN",normalize_token),("cookie","OIC_COOKIE",normalize_cookie),("output_dir","OIC_OUTPUT_DIR",str)):
                if k in changes:
                    updates[key]=fn(changes[k])
            if updates:
                update_env(updates)
        return self.auth()

    def open_designer(self,p):
        from oic_parallel_collector import launch_terminal_window
        self.assert_idle()
        mode=p["mode"]
        if mode not in ("query","job"):
            raise UIError("INVALID_PAYLOAD","Invalid designer mode")
        cmd=[sys.executable,str(Path(__file__).resolve()),"--designer" if mode=="query" else "--job-designer",
             "--selection-file",str(self.query_path),"--jobs-file",str(self.job_path)]
        if mode=="job" and p.get("job_id"):
            cmd+=["--edit-job",p["job_id"]]
        launch_terminal_window([cmd],title="OIC | "+mode.title()+" Designer",cwd=BASE_DIR,
            tab_titles=["OIC | "+mode.title()+" Designer"],keep_open=False,maximized=True)
        return {}

    def validate_auth(self,force=False):
        from oic_all_dim import ensure_shared_auth,run_auto_auth,supervisor_lock
        with supervisor_lock():
            if force:
                run_auto_auth(self.stop_event.is_set,force=True)
            else:
                ensure_shared_auth("AH",self.stop_event.is_set,validate=True)
        self.emit("auth.updated",self.auth())

    def dispatch(self,name,p):
        from oic_all_dim import AUTH_RETRY_PATH,auth_status
        if self.mode!="main" and name in ("job.prepare","job.run","query.run","collection.resume","catalog.export","inventory.refresh","catalog.refresh_all","auth.save","auth.auto","auth.validate"):
            raise UIError("INVALID_COMMAND","Use the main window for this operation")
        if name in ("system.initialize","system.snapshot"):
            return self.snapshot()
        if name in ("auth.get_status","auth.reload"):
            return self.auth()
        if name=="auth.save":
            result=self.save_credentials(p)
            self.last_validation=0
            return result
        if name=="auth.auto":
            if self.operation_id and self.operation_kind not in ("JOB_PLAN","CATALOG_EXPORT") and auth_status().get("state") in ("WAITING_AUTH","AUTH_RETRY_WAIT") and not self.stop_event.is_set():
                AUTH_RETRY_PATH.touch()
                return {"accepted":True}
            return self.start_operation("AUTH",self.validate_auth,True)
        if name=="auth.validate":
            return self.start_operation("AUTH",self.validate_auth)
        if name in ("catalog.overview","inventory.summary"):
            return self.reload_catalogs()
        if name=="catalog.fields":
            return self.fields(p["cube"],p.get("cursor"),p.get("limit",500))
        if name in ("catalog.refresh","catalog.verify","catalog.refresh_all"):
            return self.start_operation("CATALOG",self.catalog_workflow,{"catalog.refresh":"catalog","catalog.verify":"verify","catalog.refresh_all":"all"}[name],p.get("cube"))
        if name=="catalog.verify_field":
            return self.start_operation("CATALOG_VERIFY",self.verify_one,p["cube"],p["field_id"])
        if name=="inventory.refresh":
            return self.start_operation("MEMBER_REFRESH",_shared_prepare_dimensions_worker,self,self.catalog_snapshot,"","","members")
        if name=="catalog.export":
            return self.start_operation("CATALOG_EXPORT",_shared_export_catalog_worker,self,self.catalog_snapshot)
        if name=="query.initialize":
            return self.query_initial()
        if name=="query.preview":
            q=ui_query_config(p["draft"])
            return {"mdx":selected_mdx(q),"row_count":len(q["x"]),"column_count":len(q["y"]),"measure_count":len(q["measures"])}
        if name=="query.apply":
            return self.apply_query(p)
        if name=="query.manage":
            return self.manage(p,False)
        if name=="job.initialize":
            return self.job_initial()
        if name=="job.validate":
            return ui_job_config(p["config"],self.catalog_snapshot)
        if name=="job.apply":
            return self.apply_job(p)
        if name=="job.adopt":
            return self.adopt(p)
        if name=="job.manage":
            return self.manage(p,True)
        if name in ("job.prepare","job.run","collection.resume"):
            iid=p.get("item_id")
            if name=="collection.resume" and isinstance(iid,str) and iid.startswith("Q"):
                return self.start_operation("QUERY_COLLECTION",self.batch,iid)
            status="PENDING" if name=="job.prepare" else "READY"
            jobs=[j for j in read_applied_jobs(self.job_path)["jobs"] if j["status"]==status and (name!="collection.resume" or j["job_id"]==iid)]
            if not jobs:
                raise UIError("JOB_PLAN_REQUIRED","No eligible jobs")
            return self.start_operation("JOB_PLAN" if status=="PENDING" else "JOB_COLLECTION",
                _shared_prepare_pending_jobs_worker if status=="PENDING" else _shared_all_collection_worker,self,jobs,self.catalog_snapshot)
        if name=="query.run":
            return self.start_operation("QUERY_COLLECTION",self.batch)
        if name=="operation.stop":
            return self.stop(p["operation_id"])
        if name=="operation.force_stop":
            if p.get("operation_id")!=self.operation_id or not self.active_run:
                raise UIError("INVALID_COMMAND","Force stop is only for the active custom query batch")
            self.confirm("CONFIRM_FORCE_STOP",self.operation_id,p.get("confirmation"),"หยุดคำขอทันที?",{})
            self.stop_event.set()
            (self.active_run/"force_stop.flag").touch()
            return {"accepted":True}
        if name=="system.open_designer":
            return self.open_designer(p)
        if name=="system.open_output":
            target=resolve_output_path(read_env().get("OIC_OUTPUT_DIR","output")).resolve() if p.get("target")=="query" else BASE_DIR/"output"
            target.mkdir(parents=True,exist_ok=True)
            if os.name=="nt":
                os.startfile(str(target))
            else:
                subprocess.Popen(["xdg-open",str(target)],stdin=subprocess.DEVNULL,stdout=subprocess.DEVNULL,stderr=subprocess.DEVNULL)
            return {}
        if name=="system.shutdown":
            self.shutdown_event.set()
            self.stop_event.set()
            return {"accepted":True}
        raise UIError("INVALID_COMMAND","Unknown command")

    def poll(self):
        while not self.shutdown_event.wait(1):
            try:
                auth=self.auth()
                if auth!=self.last_auth:
                    self.last_auth=auth
                    self.emit("auth.updated",auth)
                    if auth.get("auth",{}).get("state")!=getattr(self,"last_auth_state",None):
                        self.last_auth_state=auth["auth"]["state"]
                        self.info("AUTH | "+self.last_auth_state)
                if self.mode=="main" and not self.operation_id:
                    external=self.external_activity()
                    if external!=self.external:
                        self.external=external
                        self.emit("operation.progress",self.operation())
                if self.mode=="main" and time.monotonic()-self.last_job_poll>=4:
                    self.last_job_poll=time.monotonic()
                    lists=self.lists()
                    if lists!=self.last_lists:
                        self.last_lists=lists
                        self.emit("job.list_changed",lists)
                if self.mode=="main" and not self.operation_id and not self.external and time.monotonic()-self.last_validation>=SESSION_RECHECK_SECONDS:
                    self.last_validation=time.monotonic()
                    try:
                        self.start_operation("AUTH",self.validate_auth)
                    except (RuntimeError,ValueError):
                        pass
            except Exception as exc:
                self.info(exc)

    def shutdown(self):
        self.shutdown_event.set()
        self.stop_event.set()
        if self.active_run:
            (self.active_run/"stop.flag").touch()
        thread=self.operation_thread
        if thread:
            thread.join()


def run_ui_backend(args):
    # Duplicate the pipe before redirecting ordinary engine output. Native and
    # inherited subprocess stdout must never corrupt the protocol.
    protocol=os.fdopen(os.dup(sys.stdout.fileno()),"w",encoding="utf-8",buffering=1)
    null=os.open(os.devnull,os.O_WRONLY)
    os.dup2(null,sys.stdout.fileno())
    os.dup2(null,sys.stderr.fileno())
    os.close(null)
    write_lock=threading.Lock()
    sequence=0
    def write(message):
        line=json.dumps(message,ensure_ascii=False,allow_nan=False,default=str)
        if len(line.encode("utf-8"))>UI_MESSAGE_MAX_BYTES:
            raise UIError("INVALID_PAYLOAD","Response exceeds maximum size")
        protocol.write(line+"\n")
        protocol.flush()
    def emit(name,payload):
        nonlocal sequence
        with write_lock:
            sequence+=1
            try:
                write(dict(version=1,type="event",name=name,payload=payload,sequence=sequence,timestamp=time.time()))
            except (BrokenPipeError,OSError):
                # Frontend disappeared: stop owned work, never fail a committed request because of UI telemetry.
                backend.shutdown_event.set()
                backend.stop_event.set()
    backend=OICBackend(args,emit)
    lock_path=BASE_DIR/"output"/("opentui-main.instance" if backend.mode=="main" else "opentui-"+backend.mode+".instance")
    try:
        with applied_list_write_lock(lock_path):
            backend.reload_catalogs()
            backend.adopt_legacy()
            if backend.mode=="main":
                backend.external=backend.external_activity()
            emit("system.ready",{"mode":backend.mode})
            poller=threading.Thread(target=backend.poll,daemon=True)
            poller.start()
            while not backend.shutdown_event.is_set():
                raw=sys.stdin.buffer.readline(UI_COMMAND_MAX_BYTES+1)
                if not raw:
                    break
                if len(raw)>UI_COMMAND_MAX_BYTES:
                    raise UIError("INVALID_PAYLOAD","Command too large")
                command=json.loads(raw.decode("utf-8"))
                cid=command.get("id")
                name=command.get("name")
                try:
                    if command.get("version")!=1 or command.get("type")!="command" or not isinstance(command.get("payload"),dict):
                        raise UIError("INVALID_PAYLOAD","Invalid protocol envelope")
                    result=backend.dispatch(name,command["payload"])
                    payload=dict(ok=True,result=result,error=None)
                except Exception as exc:
                    payload=dict(ok=False,result=None,error=dict(code=getattr(exc,"code","INVALID_CONFIG" if isinstance(exc,ValueError) else "INTERNAL_ERROR"),
                        message=ui_safe_text(exc),details=getattr(exc,"details",None)))
                with write_lock:
                    write(dict(version=1,type="response",id=cid,name=name,payload=payload,timestamp=time.time()))
            backend.shutdown()
            poller.join(timeout=3)
        return 0
    except (BrokenPipeError,KeyboardInterrupt):
        backend.shutdown()
        return 130
    except Exception as exc:
        try:
            emit("system.error",{"message":ui_safe_text(exc)})
        except Exception:
            pass
        backend.shutdown()
        return 1
    finally:
        protocol.close()


def launch_opentui(args):
    bun=shutil.which("bun") or shutil.which("bun.exe")
    if not bun:
        raise RuntimeError("Bun is required: winget install Oven-sh.Bun; reopen the terminal")
    if not UI_ENTRY_PATH.is_file() or not (BASE_DIR/"node_modules"/"@opentui"/"react"/"package.json").is_file():
        raise RuntimeError("OpenTUI dependencies missing. Run bun install in the project directory.")
    command=[bun,"run",str(UI_ENTRY_PATH),"--python",sys.executable,"--project-root",str(BASE_DIR),
             "--mode","job" if args.job_designer else "query" if args.designer else "main",
             "--selection-file",str((BASE_DIR/args.selection_file).resolve()),"--jobs-file",str(Path(args.jobs_file).resolve()),
             "--category",args.category]
    if args.edit_job:
        command+=["--edit-job",args.edit_job]
    process=subprocess.Popen(command,cwd=BASE_DIR)
    try:
        return process.wait()
    except KeyboardInterrupt:
        # Foreground renderer handles Ctrl+C and requests backend shutdown.
        return process.wait()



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


    class OICJobDesigner(App):
        TITLE="OIC Job Designer"
        CSS="""
        Screen { background: #111c25; }
        #job_workspace { padding: 1 2; height: 1fr; overflow-y: auto; }
        .job_row { height: 3; }
        .job_row Label, .job_row Checkbox, .job_row Input { width: 1fr; }
        .job_row Button { width: 1fr; min-width: 8; }
        #job_designer_summary, #job_designer_error { height: auto; min-height: 2; color: #c9b996; }
        #job_designer_error { color: #ed9898; }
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
            self.syncing=False

        def compose(self):
            yield Header()
            with Vertical(id="job_workspace"):
                yield Static("OIC / JOB DESIGNER")
                yield Static("01 / REQUEST CONFIGURATION")
                for key,label in (("workers","Workers"),("years_per_request","Years per Request"),
                                  ("members_per_request","Members per Request"),("timeout","Timeout (s)"),("delay","Delay (s)")):
                    with Horizontal(classes="job_row"):
                        yield Label(label)
                        yield Input(str(self.initial[key]),id="jc_"+key)
                yield Static("Measures: ALL EXECUTABLE")
                yield Static("02 / COLLECTION SCOPE")
                with Horizontal(classes="job_row"):
                    yield Button("SELECT ALL",id="jc_all")
                    yield Button("CLEAR",id="jc_clear")
                with Horizontal(classes="job_row"):
                    yield Label("Category")
                    for kind in ("FY","UY","AY"):
                        yield Checkbox(kind,id="jc_col_"+kind)
                for code in ("AH","FI","MR","MI","MV"):
                    with Horizontal(classes="job_row"):
                        yield Checkbox(code,id="jc_row_"+code)
                        for kind in ("FY","UY","AY"):
                            cube=f"{code}/{kind}"
                            p,c,f=self.catalogs[cube]
                            label=kind if cube in self.available and c.get("web_scope_ready") and f else "N/A" if p["availability"]=="NOT_AVAILABLE" else "CATALOG REQUIRED" if cube in self.available else "UNKNOWN"
                            yield Checkbox(label,id="jc_cube_"+code+"_"+kind,disabled=cube not in self.available)
                yield Static("",id="job_designer_summary")
                yield Static("",id="job_designer_error")
                if self.legacy:
                    with Horizontal(classes="job_row"):
                        yield Select([(f"{pid[:12]} | W:{c['workers']} X:{c['members_per_request']} | {len(c['scope'])} cubes",pid)
                                      for pid,c,_ in self.legacy],prompt="Existing preparation",id="jc_legacy")
                        yield Button("ADOPT PLAN",id="jc_adopt")
                with Horizontal(classes="job_row"):
                    yield Button("RESET",id="jc_reset")
                    yield Button("CANCEL",id="jc_cancel")
                    yield Button("APPLY",id="jc_apply",variant="success")
            yield Footer()

        def on_mount(self):
            self.set_scope(self.initial.get("scope") or self.available)
            missing=set(self.initial.get("scope") or ())-set(self.available)
            if missing:
                self.query_one("#job_designer_error",Static).update("Saved scope unavailable: "+", ".join(sorted(missing)))

        def cube_widget(self,cube):
            return self.query_one("#jc_cube_"+cube.replace("/","_"),Checkbox)

        def selected_scope(self):
            return [cube for cube in self.available if self.cube_widget(cube).value]

        def set_scope(self,scope):
            self.syncing=True
            try:
                for cube in self.available:
                    widget=self.cube_widget(cube)
                    with widget.prevent(Checkbox.Changed):
                        widget.value=cube in scope
                for code in ("AH","FI","MR","MI","MV"):
                    keys=[k for k in self.available if k.startswith(code+"/")]
                    widget=self.query_one("#jc_row_"+code,Checkbox)
                    widget.disabled=not keys
                    with widget.prevent(Checkbox.Changed):
                        widget.value=bool(keys) and all(k in scope for k in keys)
                for kind in ("FY","UY","AY"):
                    keys=[k for k in self.available if k.endswith("/"+kind)]
                    widget=self.query_one("#jc_col_"+kind,Checkbox)
                    widget.disabled=not keys
                    with widget.prevent(Checkbox.Changed):
                        widget.value=bool(keys) and all(k in scope for k in keys)
            finally:
                self.syncing=False
            self.update_summary()

        def on_checkbox_changed(self,event):
            if self.syncing or not self.is_mounted:
                return
            name=event.checkbox.id or ""
            selected=set(self.selected_scope())
            if name.startswith("jc_row_") or name.startswith("jc_col_"):
                # Ignore queued notifications for group values already updated by set_scope.
                if event.value!=event.checkbox.value:
                    return
                group=name.rsplit("_",1)[-1]
                keys=[k for k in self.available if k.startswith(group+"/") or k.endswith("/"+group)]
                if bool(keys) and all(k in selected for k in keys)==event.value:
                    return
                selected.update(keys) if event.value else selected.difference_update(keys)
            self.set_scope(selected)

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
                label=f"W:{c['workers']} X:{c['members_per_request']} Y:{c['years_per_request']} T:{c['timeout']}s D:{c['delay']}s"
            except (ValueError,OverflowError):
                label="Invalid configuration"
            self.query_one("#job_designer_summary",Static).update(
                f"{label} | Selected Cubes {len(scope)}/{len(self.available)} | "+("ALL" if scope and len(scope)==len(self.available) else ", ".join(scope)))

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
                            "Scope overlaps "+", ".join(overlap)+". New J is independent and may collect duplicate data. Press APPLY again to confirm.")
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
                self.query_one("#job_designer_error",Static).update(str(exc))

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
                self.query_one("#job_designer_error",Static).update(str(exc))

        def on_button_pressed(self,event):
            key=event.button.id
            if key=="jc_adopt":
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
                for name,value in self.defaults.items():
                    self.query_one("#jc_"+name,Input).value=str(value)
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

        CSS = """
        Screen { background: #0d141b; color: #dce5e9; }
        Header, Footer { background: #17232e; color: #dce5e9; }
        #workspace { height: 1fr; padding: 0 1; overflow-y: auto; }
        #brand_row { height: 3; margin-top: 1; background: #17232e; }
        #brand { width: 1fr; height: 3; padding: 0 1; border-left: thick #ac9b79;
                 content-align: left middle; text-style: bold; color: #e9e7df; }
        Button { height: 3; background: #2c4c5d; color: #e6ebed; min-width: 8; }
        Button:hover { background: #375c6c; }
        Button:focus { background: #416778; color: #ffffff; }
        Button:disabled { opacity: 0.45; }
        #brand_row Button { width: auto; margin-left: 1; }
        #auth_row { height: 8; margin-top: 1; }
        .auth_panel { width: 1fr; height: 1fr; padding: 0 1;
                      background: #16232e; border: solid #304352; }
        #auth_row .auth_panel { margin-right: 1; }
        #auth_row #auth_action { margin-right: 0; }
        .auth_heading, .section_title { height: 1; color: #c9b996; text-style: bold; }
        .auth_content { height: auto; color: #d5e1e6; }
        #auto_auth { width: 1fr; }
        #settings_panel { display: none; height: auto; margin-top: 1; padding: 0 1 1 1;
                          border: solid #304352; background: #16232e; }
        #auth_details { height: auto; color: #aebdc6; }
        #credentials { height: 5; }
        .credential_group { width: 1fr; margin-right: 1; }
        .input_label { height: 1; color: #96a8b4; text-style: bold; }
        .input_hint { height: auto; color: #8599a5; }
        Input { height: 3; background: #16232e; color: #e5ebed; border: tall #304352; }
        Input:focus { border: tall #ac9b79; }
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
                   border: solid #304352; background: #101a22; }
        #catalog_status, #member_status { height: auto; color: #aebdc6; }
        #cube_matrix { height: auto; color: #dce5e9; }
        #job_header { height: 3; align: left middle; }
        #job_header .section_title { width: 1fr; }
        #job_header Button { width: auto; margin-left: 1; }
        #job_lists { height: 11; min-height: 9; }
        #applied_panel, #pending_panel { width: 1fr; height: 1fr; border: solid #304352;
                                        background: #16232e; padding: 0 1; }
        #applied_panel { margin-right: 1; }
        #applied_title, #pending_job_title { height: 1; color: #c9b996; text-style: bold; }
        #applied_query_list, #pending_job_list { height: 1fr; overflow-y: auto; }
        #selected_query_summary { width: 1fr; height: auto; color: #9fb0ba; }
        #selection_actions { height: 3; align: left middle; margin-top: 1; }
        #selection_actions Button { width: 9; margin-left: 1; }
        #run_queries, #start { background: #23685f; }
        #stop, #force_stop { background: #633d40; }
        #force_stop { display: none; }
        #progress_panel { height: auto; min-height: 8; }
        #status { height: auto; min-height: 1; color: #c7d3da; }
        #collection_metrics { height: auto; min-height: 1; color: #91d1e3; }
        #progress { height: 2; }
        #monitor_actions { height: 3; align: right middle; }
        #monitor_actions Button { width: 14; margin-left: 1; }
        #activity_panel { height: 1fr; min-height: 6; margin-top: 1; border: solid #293c49; background: #101a22; }
        #activity_title { height: 1; padding-left: 1; background: #17232e; color: #c9b996; text-style: bold; }
        #activity { height: 1fr; padding: 0 1; background: #101a22; }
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
                        yield Button("AUTO AUTH",id="auto_auth")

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
                    yield Static("FIELD CATALOG / Local caches",id="catalog_status")
                    yield Static("MEMBER INVENTORY / NOT PREPARED",id="member_status")
                    yield Static("",id="cube_matrix")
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
                            with Horizontal(classes="actions"):
                                yield Button("RUN Q",id="run_queries")
                                yield Button("RUN J",id="start")
                                yield Button("RESUME",id="resume_run")
                        with Vertical(id="pending_panel"):
                            yield Static("PENDING JOBS — 0",id="pending_job_title")
                            yield OptionList(id="pending_job_list",compact=True,markup=False)
                            with Horizontal(classes="actions"):
                                yield Button("JOB PLAN",id="job_plan")
                    with Horizontal(id="selection_actions"):
                        yield Static("SELECTED: NONE",id="selected_query_summary")
                        yield Button("EDIT",id="edit_selected")
                        yield Button("REMOVE",id="remove_selected")
                        yield Button("UP",id="move_selected_up")
                        yield Button("DOWN",id="move_selected_down")

                with Vertical(id="progress_panel",classes="section"):
                    yield Static("04 / OPERATION & COLLECTION MONITOR",classes="section_title")
                    yield Static("READY / Waiting for user action",id="status",markup=False)
                    yield Static("WORKER SLOTS — | SPEED — | ETA —",id="collection_metrics",markup=False)
                    yield ProgressBar(total=100,show_eta=False,show_percentage=True,id="progress")
                    with Horizontal(id="monitor_actions"):
                        yield Button("STOP",id="stop")
                        yield Button("FORCE STOP",id="force_stop")

                with Vertical(id="activity_panel"):
                    yield Static("05 / ACTIVITY LOG",id="activity_title")
                    yield RichLog(id="activity",markup=True,highlight=False,wrap=True,auto_scroll=True)
            yield Footer()

        # ====================================================
        # INITIALIZATION
        # ====================================================

        def on_mount(self) -> None:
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
            self.set_interval(1.0, self.poll_selected_run)
            self.set_interval(1.0, self.poll_applied_selection)
            from oic_all_dim_prepare import load_all_catalogs
            self.catalog_snapshot = load_all_catalogs()
            self.field_catalog = self.catalog_snapshot["MV/FY"][1]
            self.update_catalog_summary()
            self.reload_member_summary()

            # Load local configuration without making
            # any network requests.

            self.reload_from_env(
                auto_check=False
            )
            # Resolve the configured output location before restoring the
            # Applied Query List or reconnecting to an active batch.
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

            # Live local JWT countdown.
            self.set_interval(
                1.0,
                self.refresh_auth_cards,
            )

            # Periodically detect external .env changes.
            self.set_interval(
                3.0,
                self.watch_env_file,
            )

            # Revalidate Session while the application
            # remains open. Does not run before UI startup.
            self.set_interval(
                SESSION_RECHECK_SECONDS,
                self.periodic_session_check,
            )

            # Initial network validation starts AFTER
            # the UI has mounted and become usable.
            self.set_timer(
                0.5,
                self.action_check_session,
            )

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
            from oic_all_dim import credential_values,auth_status,jwt_exp,AUTH_RECOVERY_STATES
            status=auth_status()
            active=self.busy or self.active_run is not None or self.catalog_running
            if active or not self.dirty:
                signature=env_signature()
                if signature!=self.last_env_signature:
                    cookie,token=credential_values()
                    self.last_cookie_value=cookie
                    self.last_token_value=token
                    self.active_token=token
                    self.query_one("#cookie",Input).value=cookie
                    self.query_one("#token",Input).value=token
                    self.last_env_signature=signature
                    self.dirty=False
                    self.cookie_state="NOT CHECKED" if cookie else "MISSING"
                if status.get("state") in ("REFRESHING",*AUTH_RECOVERY_STATES,"ERROR","STOPPED"):
                    self.auth_operation=status["state"]
                    self.cookie_state=status.get("cookie_status","NOT CHECKED")
                elif status.get("cookie_status")=="VALID" and status.get("expires")==jwt_exp(self.token_value()):
                    self.cookie_state="VALID"
                    self.auth_operation="IDLE"
                    if status.get("last_check"):
                        self.cookie_checked_at=datetime.fromtimestamp(status["last_check"]).strftime("%H:%M:%S")
                    self.cookie_message="Shared authentication validated"
                event=status.get("updated_at")
                if event and event!=getattr(self,"last_auth_event",None):
                    self.last_auth_event=event
                    self.info("AUTH | "+status.get("state","IDLE"))
            self.query_one("#auto_auth",Button).disabled=(bool(getattr(self,"offline_operation",None)) or self.auth_check_running or
                (active and (self.stop_event.is_set() or status.get("state") not in ("WAITING_AUTH","AUTH_RETRY_WAIT"))))
            self.refresh_auth_cards()

        def watch_env_file(self) -> None:
            if self.auth_check_running:
                return
            if self.busy or self.catalog_running or self.active_run is not None:
                self.sync_runtime_credentials()
                return
            if not self.dirty and env_signature()==self.last_env_signature:
                self.sync_runtime_credentials()

            current_signature = (
                env_signature()
            )

            if (
                current_signature
                == self.last_env_signature
            ):
                return

            if self.dirty:
                # Preserve unsaved editor changes.
                return

            self.info(
                "External .env change detected. Reloading.",
                "warning",
            )

            self.reload_from_env(
                auto_check=True
            )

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

        def action_start_collection(self,jid=None) -> None:
            if self.busy or self.catalog_running or self.auth_check_running or self.active_run is not None:
                return
            try:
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
            self.all_collection_worker(jobs,self.catalog_snapshot)

        @work(thread=True,group="all-collection",exclusive=True)
        def all_collection_worker(self,jobs,catalogs):
            return _shared_all_collection_worker(self,jobs,catalogs)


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
            self.active_job_id=None
            self.set_busy(False)
            self.query_one("#collection_metrics",Static).update("WORKER SLOTS — | SPEED — | ETA —")
            self.poll_jobs(force=True)
            self.watch_env_file()
            self.reload_member_summary()
            completed=sum(state=="COMPLETED" for _,state,_ in outcomes)
            status="ERROR" if error else "STOPPED" if self.stop_event.is_set() else "COMPLETED" if completed==total else "INCOMPLETE"
            detail=f"COLLECTION {status} / {completed}/{total} completed / {total-len(outcomes)} not started"
            for jid,state,export in outcomes:
                self.info(f"{jid} / {state} / Excel {export}","success" if state=="COMPLETED" else "warning")
            if completed==total:
                self.query_one("#progress",ProgressBar).update(total=1,progress=1)
            self.query_one("#status",Static).update(detail)
            self.info(detail+(" / "+error if error else ""),"error" if error else "info")

        def action_stop_collection(self) -> None:
            if self.active_run is not None:
                (self.active_run / "stop.flag").touch()
                self.info("STOPPING / No new queries or tasks; workers finish active requests.", "warning")
                self.query_one("#status", Static).update("STOPPING / Waiting for workers")
                return
            if not self.busy:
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
            return _shared_prepare_pending_jobs_worker(self,pending,catalogs)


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
            return _shared_export_catalog_worker(self,catalogs)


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
            return _shared_prepare_dimensions_worker(self,catalogs,cookie,token,mode)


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
            totals=dict(total=0,verified=0,mapped=0,unverified=0,unsupported=0,selectable=0)
            saved=expected=done=hierarchies=counted=partial=failed=ready=available=0
            views=measures=unresolved_views=unresolved_measures=0
            snapshot=self.member_inventory
            matrix=Table(box=None,expand=True,padding=(0,1),show_header=True,header_style="bold #91d1e3")
            matrix.add_column("CLASS",no_wrap=True,width=6)
            for kind in CUBE_TYPES:
                matrix.add_column(kind,ratio=1)
            for code in QUERY_PROFILES:
                cells=[]
                for kind in CUBE_TYPES:
                    key=f"{code}/{kind}"
                    profile,catalog,_=self.catalog_snapshot.get(key,({}, {}, []))
                    status=profile.get("availability","UNKNOWN")
                    self.catalog_statuses[key]=status
                    inventory=snapshot.get("cubes",{}).get(key,{})
                    if status=="NOT_AVAILABLE":
                        cells.append(Text("N/A",style="#8599a5"))
                        continue
                    if not catalog.get("web_scope_ready"):
                        cells.append(Text("CATALOG REQUIRED" if status=="AVAILABLE" else status,style="#dfbf86"))
                        continue
                    summary=catalog_verification_summary(catalog)
                    available+=status=="AVAILABLE"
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
                    cells.append(Text.assemble((f"F {summary['verified']}/{summary['total']}","#91d1e3"),
                                               "  |  ",(f"H {h}","#79c7aa" if n and complete==n else "#dfbf86")))
                matrix.add_row(code,*cells)
            coverage=100*totals["verified"]/totals["total"] if totals["total"] else 0
            self.query_one("#catalog_status",Static).update(Text(
                f"GETSTRUCTURE | CUBES {available}/{len(QUERY_PROFILES)*len(CUBE_TYPES)} | FIELDS {totals['total']:,} | "
                f"VERIFIED {totals['verified']:,} ({coverage:.2f}%) | MAPPED {totals['mapped']:,} | "
                f"UNVERIFIED {totals['unverified']:,} | UNSUPPORTED {totals['unsupported']:,}\n"
                f"VIEWS {views:,} | MEASURES {measures:,} | SELECTABLE {totals['selectable']:,} | F = Verified / Total; H = Complete / Total hierarchies"))
            if snapshot.get("error"):
                member_text="MEMBER INVENTORY / SUMMARY UNAVAILABLE | "+str(snapshot["error"])
            else:
                source="LOCAL" if snapshot.get("prep") else "MULTI-PREPARATION" if any(c.get("source_preparation") for c in snapshot.get("cubes",{}).values()) else "NOT PREPARED"
                member_text=(f"MEMBERS {saved:,} / {expected:,} COUNTED | HIERARCHIES {done}/{hierarchies} | COUNTS {counted}/{hierarchies} | "
                             f"PARTIAL {partial} | FAILED {failed} | READY CUBES {ready}/{available} | {source}\n"
                             f"UNRESOLVED VIEWS {unresolved_views:,} | MEASURES {unresolved_measures:,}")
            self.query_one("#member_status",Static).update(Text(member_text))
            self.query_one("#cube_matrix",Static).update(matrix)

        def start_catalog_workflow(self,mode):
            if self.busy or self.active_run is not None or self.catalog_running or self.auth_check_running:
                self.info("Another operation is running.","warning")
                return
            self.save_credentials()
            self.cancel_auth_timer()
            self.stop_event.clear()
            self.catalog_running=True
            self.set_busy(True)
            self.catalog_workflow_worker(mode,self.cookie_value(),self.token_value())

        @work(thread=True,group="catalog-workflow",exclusive=True)
        def catalog_workflow_worker(self,mode,cookie,token):
            return _shared_catalog_workflow_worker(self,mode,cookie,token)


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
            if mode=="all" and status=="READY":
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

        CSS = """
        Screen {
            background: #0d141b;
            color: #dce5e9;
        }

        Header, Footer {
            background: #17232e;
        }

        #designer_root {
            height: 1fr;
            padding: 0 2 1 2;
        }

        #designer_title {
            height: 3;
            background: #17232e;
            padding: 1 2;
            color: #c9b996;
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
            min-height: 15;
        }

        #catalog_left {
            width: 1fr;
            margin-right: 1;
            padding: 0 1;
            border: solid #304352;
            background: #111c25;
        }

        #query_right {
            width: 1fr;
            padding: 0 1;
            border: solid #304352;
            background: #111c25;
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
            color: #c9b996;
            text-style: bold;
        }

        .designer_axis {
            height: 1fr;
            min-height: 4;
            margin-bottom: 1;
        }

        .designer_axis OptionList {
            width: 1fr;
            height: 1fr;
            border: solid #304352;
            background: #13202b;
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
        #duplicate_confirm { background: #665334; }
        #duplicate_cancel { background: #633d40; }

        Button {
            background: #2c4c5d;
            color: #e6ebed;
        }

        Button:focus {
            background: #416778;
        }

        Input {
            background: #16232e;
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

        def on_mount(self) -> None:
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


# ============================================================
# ENTRY POINT
# ============================================================

def main() -> int:
    parser = argparse.ArgumentParser(
        description=(
            "OIC XMLA Collector "
            "/ Live Authentication Terminal UI"
        )
    )

    parser.add_argument("--ui-backend",action="store_true",help=argparse.SUPPRESS)
    parser.add_argument("--legacy-ui",action="store_true",help="Open the previous Textual interface")
    parser.add_argument("--job-designer",action="store_true")
    parser.add_argument("--jobs-file",default=str(JOB_LIST_PATH))
    parser.add_argument("--edit-job")
    parser.add_argument("--designer", action="store_true",
                        help="Open the dedicated query designer")
    parser.add_argument("--selection-file", type=str, default="output/applied_queries.json")
    parser.add_argument("--category", choices=list(PROFILES), default="MV")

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
        help=(
            "Run collection without Terminal UI"
        ),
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

    if (
        args.timeout < 1
        or args.retries < 1
    ):
        parser.error(
            "--timeout and --retries must be positive"
        )

    # --cli is now an interactive UI alias.
    # It never starts authentication before UI startup.
    #
    # Explicit headless mode remains available for
    # scripts and scheduled jobs.

    if args.headless or args.test_only:
        return run_headless(args)

    if args.ui_backend:
        return run_ui_backend(args)

    try:
        if args.legacy_ui:
            launch_terminal_ui(args)
            return 0
        return launch_opentui(args)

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
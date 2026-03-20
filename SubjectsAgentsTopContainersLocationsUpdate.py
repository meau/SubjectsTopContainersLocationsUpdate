#!/usr/bin/env python3
"""
Combined ArchivesSpace production updater.

What it does in one run:
1. Create or find top containers and link them to archival objects.
2. Attach locations to top containers using production-safe lookup caches.
3. Create or find spreadsheet-driven subjects and corporate agents, then link them to archival objects.

Key production choices:
- No id.loc.gov reconciliation.
- Spreadsheet values are treated as authorized.
- Safer append-style writes:
  - fresh GET before each AO/top-container append
  - write only if the target ref is still missing
  - verify location writes by re-GET
- Location step integrates the newer grouped/cache-based logic.
"""

from __future__ import annotations

import argparse
import csv
import json
import re
import sys
import time
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd
from asnake.client import ASnakeClient

COL_EADID = "EAD ID"
COL_COMPONENT_ID = "Component Unique Identifier"
COL_TOP_CONTAINER = "Top Container"
COL_LOCATION = "ArchivesSpace Location"

SUBJECT_TERM_RE = re.compile(r"^Subject\s+\((\d+)\)\s+Term$", re.IGNORECASE)
CORP_AGENT_NAME_RE = re.compile(r"^Corporate Agent header string\((\d+)\)$", re.IGNORECASE)

SUBJECT_AUTHORITY_COL_FMT = "Subject ({n}) Authority ID"
CORP_AGENT_AUTHORITY_COL_FMT = "Corporate Agent ({n}) Authority ID"

DEFAULT_TC_TYPE = "roll"
DEFAULT_INSTANCE_TYPE = "mixed_materials"
DEFAULT_CONTAINER_LOCATION_STATUS = "current"
DEFAULT_SUBJECT_TERM_TYPE = "topical"
DEFAULT_SUBJECT_SOURCE = "local"
DEFAULT_AGENT_NAME_SOURCE = "local"
DEFAULT_LINKED_AGENT_ROLE = "subject"
ONLY_SET_AUTHORITY_IF_BLANK = True

ROLE_NORMALIZATION = {
    "creator": "creator",
    "cre": "creator",
    "author": "creator",
    "originator": "creator",
    "source": "creator",
    "subject": "subject",
    "subj": "subject",
}

WS_RE = re.compile(r"\s+")
LOCATION_RE = re.compile(r"SHELF\s+(\d+)\.(\d+)\.([A-Za-z])\.(\d+)", flags=re.IGNORECASE)
PROGRESS_EVERY = 100


@dataclass(frozen=True)
class Secrets:
    baseurl: str
    username: str
    password: str
    repository: int
    verify_ssl: bool = True
    vocabulary_uri: str = "/vocabularies/1"


@dataclass(frozen=True)
class TopContainerKey:
    tc_type: str
    indicator: str


LocationKey = Tuple[str, str, str, str, str, str, str]


@dataclass
class RuntimeConfig:
    input_path: Path
    dry_run: bool
    do_top_containers: bool
    do_locations: bool
    do_reconcile: bool
    report_prefix: str
    use_persistent_lookup_caches: bool
    tc_lookup_cache_path: Path
    location_lookup_cache_path: Path


def load_secrets(path: Path) -> Secrets:
    data = json.loads(path.read_text(encoding="utf-8"))
    return Secrets(
        baseurl=str(data["baseurl"]).rstrip("/"),
        username=str(data["username"]),
        password=str(data["password"]),
        repository=int(data.get("repository", 2)),
        verify_ssl=bool(data.get("verify_ssl", True)),
        vocabulary_uri=str(data.get("vocabulary_uri", "/vocabularies/1")),
    )


def connect_aspace(secrets: Secrets) -> ASnakeClient:
    client = ASnakeClient(
        baseurl=secrets.baseurl,
        username=secrets.username,
        password=secrets.password,
        verify_ssl=secrets.verify_ssl,
    )
    client.authorize()
    return client


def api_url(baseurl: str, uri: Optional[str]) -> str:
    if not uri:
        return ""
    if uri.startswith("http://") or uri.startswith("https://"):
        return uri
    return f"{baseurl}{uri}"


def site_baseurl_from_api(baseurl: str) -> str:
    site_baseurl = baseurl.rstrip("/")
    if site_baseurl.endswith("/staff/api"):
        site_baseurl = site_baseurl[:-10]
    elif site_baseurl.endswith("/api"):
        site_baseurl = site_baseurl[:-4]
    return site_baseurl


def ui_url(baseurl: str, uri: Optional[str]) -> str:
    if not uri:
        return ""
    root = site_baseurl_from_api(baseurl)
    if uri.startswith("/repositories/") or uri.startswith("/locations/"):
        return f"{root}/staff{uri}"
    return f"{root}{uri}"


def norm_cell(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    s = str(value).strip()
    if not s:
        return ""
    if re.fullmatch(r"-?\d+\.0", s):
        s = s[:-2]
    return s


def discover_indices(columns: Iterable[str], pattern: re.Pattern[str]) -> List[int]:
    found: List[int] = []
    for col in columns:
        match = pattern.match(str(col).strip())
        if match:
            found.append(int(match.group(1)))
    return sorted(set(found))


def normalize_role(value: Any) -> str:
    raw = norm_cell(value).lower()
    if not raw:
        return DEFAULT_LINKED_AGENT_ROLE
    return ROLE_NORMALIZATION.get(raw, DEFAULT_LINKED_AGENT_ROLE)


def normalize_subject_source(value: str) -> str:
    mapping = {
        "lcsh": "lcsh",
        "library of congress subject headings": "lcsh",
        "local": "local",
        "aat": "aat",
        "mesh": "mesh",
        "tgn": "tgn",
        "rbgenr": "rbgenr",
        "gmgpc": "gmgpc",
    }
    return mapping.get(norm_cell(value).casefold(), "local")


def normalize_subject_term_type(value: str) -> str:
    mapping = {
        "topical": "topical",
        "topic": "topical",
        "geographic": "geographic",
        "genre_form": "genre_form",
        "genre/form": "genre_form",
        "genre form": "genre_form",
        "uniform_title": "uniform_title",
        "uniform title": "uniform_title",
        "cultural_context": "cultural_context",
        "cultural context": "cultural_context",
        "style_period": "style_period",
        "style period": "style_period",
        "temporal": "temporal",
        "occupation": "occupation",
        "function": "function",
    }
    return mapping.get(norm_cell(value).casefold(), "topical")


def normalize_location_string(raw_value: str) -> str:
    s = (raw_value or "").strip()
    if not s:
        return ""
    s = WS_RE.sub(" ", s)
    s = re.sub(r"[.]+$", "", s)
    return s


def parse_location_string(raw_value: str) -> Tuple[Optional[Dict[str, str]], Optional[str]]:
    s = normalize_location_string(raw_value)
    if not s:
        return None, "Blank location value"

    match = LOCATION_RE.fullmatch(s)
    if not match:
        return None, "Does not match expected SHELF floor.aisle.unit.shelf pattern"

    floor, aisle, unit, shelf = match.groups()
    parsed = {
        "raw": raw_value,
        "normalized": s,
        "floor": floor,
        "coordinate_1_label": "Aisle",
        "coordinate_1_indicator": aisle,
        "coordinate_2_label": "Unit",
        "coordinate_2_indicator": unit.upper(),
        "coordinate_3_label": "Shelf",
        "coordinate_3_indicator": shelf,
    }
    return parsed, None


def normalize_location_key(
    floor: str,
    c1_label: str,
    c1_indicator: str,
    c2_label: str,
    c2_indicator: str,
    c3_label: str,
    c3_indicator: str,
) -> LocationKey:
    return (
        str(floor).strip(),
        str(c1_label).strip(),
        str(c1_indicator).strip(),
        str(c2_label).strip(),
        str(c2_indicator).strip().upper(),
        str(c3_label).strip(),
        str(c3_indicator).strip(),
    )


def make_location_key_from_parsed(parsed: Dict[str, str]) -> LocationKey:
    return normalize_location_key(
        floor=parsed["floor"],
        c1_label=parsed["coordinate_1_label"],
        c1_indicator=parsed["coordinate_1_indicator"],
        c2_label=parsed["coordinate_2_label"],
        c2_indicator=parsed["coordinate_2_indicator"],
        c3_label=parsed["coordinate_3_label"],
        c3_indicator=parsed["coordinate_3_indicator"],
    )


def serialize_tc_key(tc_type: str, indicator: str) -> str:
    return f"{tc_type}\t{indicator}"


def deserialize_tc_key(s: str) -> Tuple[str, str]:
    tc_type, indicator = s.split("\t", 1)
    return tc_type, indicator


def serialize_location_key(key: LocationKey) -> str:
    return "\t".join(key)


def deserialize_location_key(s: str) -> LocationKey:
    parts = s.split("\t")
    if len(parts) != 7:
        raise ValueError(f"Invalid serialized location key: {s}")
    return tuple(parts)  # type: ignore[return-value]


def load_json_file(path: Path) -> dict:
    if not path.exists():
        return {}
    with path.open("r", encoding="utf-8") as f:
        return json.load(f)


def save_json_file(path: Path, obj: dict) -> None:
    with path.open("w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2, sort_keys=True)


def load_cached_tc_lookup(path: Path) -> Dict[Tuple[str, str], str]:
    raw = load_json_file(path)
    out: Dict[Tuple[str, str], str] = {}
    for key_str, uri in raw.items():
        out[deserialize_tc_key(key_str)] = uri
    return out


def save_cached_tc_lookup(path: Path, lookup: Dict[Tuple[str, str], str]) -> None:
    raw = {serialize_tc_key(k[0], k[1]): v for k, v in lookup.items()}
    save_json_file(path, raw)


def load_cached_location_lookup(path: Path) -> Dict[LocationKey, str]:
    raw = load_json_file(path)
    out: Dict[LocationKey, str] = {}
    for key_str, uri in raw.items():
        out[deserialize_location_key(key_str)] = uri
    return out


def save_cached_location_lookup(path: Path, lookup: Dict[LocationKey, str]) -> None:
    raw = {serialize_location_key(k): v for k, v in lookup.items()}
    save_json_file(path, raw)


def repo_search(
    client: ASnakeClient,
    repo_id: int,
    query: str,
    types: List[str],
    page_size: int = 10,
    extra_params: Optional[Dict[str, Any]] = None,
) -> List[Dict[str, Any]]:
    params: Dict[str, Any] = {
        "q": query,
        "page": 1,
        "page_size": page_size,
        "type[]": types,
    }
    if extra_params:
        params.update(extra_params)
    resp = client.get(f"/repositories/{repo_id}/search", params=params)
    resp.raise_for_status()
    return resp.json().get("results", [])


def get_json(client: ASnakeClient, uri: str) -> Dict[str, Any]:
    resp = client.get(uri)
    resp.raise_for_status()
    return resp.json()


def post_json(client: ASnakeClient, uri: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    resp = client.post(uri, json=payload)
    if not resp.ok:
        try:
            detail = resp.json()
        except Exception:
            detail = resp.text
        raise RuntimeError(f"POST {uri} failed with {resp.status_code}: {detail}")
    return resp.json()


def solr_search_one_repo(client: ASnakeClient, repo_id: int, q: str) -> Optional[str]:
    resp = client.get(f"/repositories/{repo_id}/search", params={"q": q, "page": 1})
    resp.raise_for_status()
    results = resp.json().get("results") or []
    return results[0].get("uri") if results else None


class RunContext:
    def __init__(self, client: ASnakeClient, secrets: Secrets, config: RuntimeConfig):
        self.client = client
        self.secrets = secrets
        self.config = config
        self.baseurl = secrets.baseurl
        self.repo_id = secrets.repository
        self.vocab_uri = secrets.vocabulary_uri

        self.resource_uri_cache: Dict[str, Optional[str]] = {}
        self.ao_uri_cache: Dict[Tuple[str, str], Optional[str]] = {}
        self.ao_json_cache: Dict[str, Dict[str, Any]] = {}
        self.tc_uri_cache: Dict[TopContainerKey, Optional[str]] = {}
        self.tc_json_cache: Dict[str, Dict[str, Any]] = {}
        self.subject_by_title_cache: Dict[str, Optional[str]] = {}
        self.subject_by_authority_cache: Dict[str, Optional[str]] = {}
        self.agent_by_title_cache: Dict[str, Optional[str]] = {}
        self.agent_by_authority_cache: Dict[str, Optional[str]] = {}

        self.created_or_found_tc_by_indicator: Dict[str, str] = {}

        self.top_container_rows: List[Dict[str, Any]] = []
        self.location_rows: List[Dict[str, Any]] = []
        self.reconcile_rows: List[Dict[str, Any]] = []
        self.weird_location_rows: List[Dict[str, Any]] = []

    def get_resource_uri(self, eadid: str) -> Optional[str]:
        eadid = norm_cell(eadid)
        if not eadid:
            return None
        if eadid not in self.resource_uri_cache:
            q = f'primary_type:resource AND ead_id:"{eadid}"'
            self.resource_uri_cache[eadid] = solr_search_one_repo(self.client, self.repo_id, q)
        return self.resource_uri_cache[eadid]

    def get_archival_object_uri(self, resource_uri: str, component_id: str) -> Optional[str]:
        resource_uri = norm_cell(resource_uri)
        component_id = norm_cell(component_id)
        if not resource_uri or not component_id:
            return None

        key = (resource_uri, component_id)
        if key in self.ao_uri_cache:
            return self.ao_uri_cache[key]

        results = repo_search(
            self.client,
            self.repo_id,
            f'component_id:"{component_id}"',
            ["archival_object"],
            page_size=10,
            extra_params={"fq": [f'resource:"{resource_uri}"']},
        )
        if results:
            uri = results[0].get("uri")
            self.ao_uri_cache[key] = uri
            return uri

        fallback_results = repo_search(
            self.client,
            self.repo_id,
            f'component_id:"{component_id}"',
            ["archival_object"],
            page_size=10,
        )
        for result in fallback_results:
            uri = result.get("uri")
            if not uri:
                continue
            ao = get_json(self.client, uri)
            if ao.get("resource", {}).get("ref") == resource_uri:
                self.ao_uri_cache[key] = uri
                return uri

        self.ao_uri_cache[key] = None
        return None

    def get_ao_json(self, ao_uri: str) -> Dict[str, Any]:
        if ao_uri not in self.ao_json_cache:
            self.ao_json_cache[ao_uri] = get_json(self.client, ao_uri)
        return self.ao_json_cache[ao_uri]

    def get_fresh_ao_json(self, ao_uri: str) -> Dict[str, Any]:
        ao = get_json(self.client, ao_uri)
        self.ao_json_cache[ao_uri] = ao
        return ao

    def save_ao_json(self, ao_uri: str, ao_json: Dict[str, Any]) -> None:
        if self.config.dry_run:
            self.ao_json_cache[ao_uri] = ao_json
            return
        post_json(self.client, ao_uri, ao_json)
        self.ao_json_cache[ao_uri] = ao_json

    def get_tc_json(self, tc_uri: str) -> Dict[str, Any]:
        if tc_uri not in self.tc_json_cache:
            self.tc_json_cache[tc_uri] = get_json(self.client, tc_uri)
        return self.tc_json_cache[tc_uri]

    def save_tc_json(self, tc_uri: str, tc_json: Dict[str, Any]) -> None:
        if self.config.dry_run:
            self.tc_json_cache[tc_uri] = tc_json
            return
        post_json(self.client, tc_uri, tc_json)
        self.tc_json_cache[tc_uri] = tc_json


def load_needed_top_container_lookup(ctx: RunContext, needed_keys: Set[TopContainerKey]) -> Dict[Tuple[str, str], str]:
    lookup: Dict[Tuple[str, str], str] = {}
    cached_lookup: Dict[Tuple[str, str], str] = {}

    if ctx.config.use_persistent_lookup_caches:
        cached_lookup = load_cached_tc_lookup(ctx.config.tc_lookup_cache_path)

    for key in needed_keys:
        tup = (key.tc_type, key.indicator)
        if tup in cached_lookup:
            lookup[tup] = cached_lookup[tup]
        elif key.tc_type == DEFAULT_TC_TYPE and key.indicator in ctx.created_or_found_tc_by_indicator:
            lookup[tup] = ctx.created_or_found_tc_by_indicator[key.indicator]

    remaining = {key for key in needed_keys if (key.tc_type, key.indicator) not in lookup}
    if not remaining:
        return lookup

    ids = list(reversed(ctx.client.get(f"/repositories/{ctx.repo_id}/top_containers", params={"all_ids": True}).json()))
    total_ids = len(ids)
    print(f"Scanning top container records in reverse for {len(remaining)} unresolved keys...")

    for i, tc_id in enumerate(ids, start=1):
        if not remaining:
            break
        uri = f"/repositories/{ctx.repo_id}/top_containers/{tc_id}"
        tc = get_json(ctx.client, uri)
        tc_type = str(tc.get("type", "")).strip().lower()
        indicator = str(tc.get("indicator", "")).strip()
        key = TopContainerKey(tc_type=tc_type, indicator=indicator)
        if key in remaining:
            lookup[(tc_type, indicator)] = uri
            remaining.remove(key)
        if i % PROGRESS_EVERY == 0 or i == total_ids:
            print(f"  Top containers scanned: {i}/{total_ids} (resolved {len(lookup)}/{len(needed_keys)}, remaining {len(remaining)})")

    if ctx.config.use_persistent_lookup_caches:
        merged = dict(cached_lookup)
        merged.update(lookup)
        save_cached_tc_lookup(ctx.config.tc_lookup_cache_path, merged)

    return lookup


def load_needed_location_lookup(ctx: RunContext, needed_location_keys: Set[LocationKey]) -> Dict[LocationKey, str]:
    lookup: Dict[LocationKey, str] = {}
    cached_lookup: Dict[LocationKey, str] = {}

    if ctx.config.use_persistent_lookup_caches:
        cached_lookup = load_cached_location_lookup(ctx.config.location_lookup_cache_path)

    for key in needed_location_keys:
        if key in cached_lookup:
            lookup[key] = cached_lookup[key]

    remaining = {key for key in needed_location_keys if key not in lookup}
    if not remaining:
        return lookup

    ids = ctx.client.get("/locations", params={"all_ids": True}).json()
    total_ids = len(ids)
    print(f"Scanning location records for {len(remaining)} unresolved keys...")

    for i, loc_id in enumerate(ids, start=1):
        if not remaining:
            break
        uri = f"/locations/{loc_id}"
        loc = get_json(ctx.client, uri)
        key = normalize_location_key(
            floor=loc.get("floor", ""),
            c1_label=loc.get("coordinate_1_label", ""),
            c1_indicator=loc.get("coordinate_1_indicator", ""),
            c2_label=loc.get("coordinate_2_label", ""),
            c2_indicator=loc.get("coordinate_2_indicator", ""),
            c3_label=loc.get("coordinate_3_label", ""),
            c3_indicator=loc.get("coordinate_3_indicator", ""),
        )
        if key in remaining:
            lookup[key] = uri
            remaining.remove(key)
        if i % PROGRESS_EVERY == 0 or i == total_ids:
            print(f"  Locations scanned: {i}/{total_ids} (resolved {len(lookup)}/{len(needed_location_keys)}, remaining {len(remaining)})")

    if ctx.config.use_persistent_lookup_caches:
        merged = dict(cached_lookup)
        merged.update(lookup)
        save_cached_location_lookup(ctx.config.location_lookup_cache_path, merged)

    return lookup


def get_or_create_top_container(ctx: RunContext, tc_type: str, indicator: str) -> Tuple[Optional[str], bool]:
    indicator = norm_cell(indicator)
    tc_type = norm_cell(tc_type).lower()
    if not indicator:
        return None, False

    key = TopContainerKey(tc_type=tc_type, indicator=indicator)
    if key in ctx.tc_uri_cache:
        uri = ctx.tc_uri_cache[key]
        if uri:
            ctx.created_or_found_tc_by_indicator[indicator] = uri
        return uri, False

    q = (
        "primary_type:top_container "
        f'AND top_container_indicator:"{indicator}" '
        f'AND top_container_type:"{tc_type}"'
    )
    uri = solr_search_one_repo(ctx.client, ctx.repo_id, q)
    if uri:
        ctx.tc_uri_cache[key] = uri
        ctx.created_or_found_tc_by_indicator[indicator] = uri
        return uri, False

    if ctx.config.dry_run:
        fake_uri = f"/repositories/{ctx.repo_id}/top_containers/DRY_RUN_{tc_type}_{indicator}"
        ctx.tc_uri_cache[key] = fake_uri
        ctx.created_or_found_tc_by_indicator[indicator] = fake_uri
        return fake_uri, True

    payload = {"jsonmodel_type": "top_container", "type": tc_type, "indicator": indicator}
    created = post_json(ctx.client, f"/repositories/{ctx.repo_id}/top_containers", payload)
    uri = created.get("uri")
    ctx.tc_uri_cache[key] = uri
    if uri:
        ctx.created_or_found_tc_by_indicator[indicator] = uri
    return uri, True


def archival_object_has_top_container(ao_json: Dict[str, Any], top_container_uri: str) -> bool:
    for inst in ao_json.get("instances", []) or []:
        sub = inst.get("sub_container") or {}
        tc = sub.get("top_container") or {}
        if tc.get("ref") == top_container_uri:
            return True
    return False


def link_top_container_to_archival_object(ctx: RunContext, ao_uri: str, top_container_uri: str) -> Tuple[bool, str]:
    if ctx.config.dry_run:
        ao = ctx.get_ao_json(ao_uri)
        if archival_object_has_top_container(ao, top_container_uri):
            return False, "Archival object already linked to this top container"
        ao.setdefault("instances", [])
        ao["instances"].append(
            {
                "jsonmodel_type": "instance",
                "instance_type": DEFAULT_INSTANCE_TYPE,
                "sub_container": {
                    "jsonmodel_type": "sub_container",
                    "top_container": {"ref": top_container_uri},
                },
            }
        )
        ctx.ao_json_cache[ao_uri] = ao
        return True, "DRY_RUN: would append new instance with top_container"

    ao = ctx.get_fresh_ao_json(ao_uri)
    if archival_object_has_top_container(ao, top_container_uri):
        return False, "Archival object already linked to this top container"

    ao.setdefault("instances", [])
    ao["instances"].append(
        {
            "jsonmodel_type": "instance",
            "instance_type": DEFAULT_INSTANCE_TYPE,
            "sub_container": {
                "jsonmodel_type": "sub_container",
                "top_container": {"ref": top_container_uri},
            },
        }
    )
    ctx.save_ao_json(ao_uri, ao)
    return True, "Appended new instance with top_container"


def get_existing_location_refs(tc_json: Dict[str, Any]) -> Set[str]:
    refs: Set[str] = set()
    for cl in tc_json.get("container_locations", []) or []:
        ref = cl.get("ref")
        if ref:
            refs.add(ref)
        else:
            loc_ref = (cl.get("location") or {}).get("ref")
            if loc_ref:
                refs.add(loc_ref)
    return refs


def append_container_location(tc: Dict[str, Any], location_uri: str) -> None:
    tc.setdefault("container_locations", [])
    tc["container_locations"].append(
        {
            "jsonmodel_type": "container_location",
            "ref": location_uri,
            "start_date": date.today().isoformat(),
            "status": DEFAULT_CONTAINER_LOCATION_STATUS,
        }
    )


def find_subject_by_title(ctx: RunContext, title: str) -> Optional[str]:
    title = norm_cell(title)
    if not title:
        return None
    if title not in ctx.subject_by_title_cache:
        results = repo_search(ctx.client, ctx.repo_id, f'title:"{title}"', ["subject"], page_size=5)
        ctx.subject_by_title_cache[title] = results[0].get("uri") if results else None
    return ctx.subject_by_title_cache[title]


def find_subject_by_authority_id(ctx: RunContext, authority_id: str) -> Optional[str]:
    authority_id = norm_cell(authority_id)
    if not authority_id:
        return None
    if authority_id not in ctx.subject_by_authority_cache:
        results = repo_search(ctx.client, ctx.repo_id, f'authority_id:"{authority_id}"', ["subject"], page_size=5)
        ctx.subject_by_authority_cache[authority_id] = results[0].get("uri") if results else None
    return ctx.subject_by_authority_cache[authority_id]


def find_agent_corporate_by_title(ctx: RunContext, title: str) -> Optional[str]:
    title = norm_cell(title)
    if not title:
        return None
    if title not in ctx.agent_by_title_cache:
        results = repo_search(ctx.client, ctx.repo_id, f'title:"{title}"', ["agent_corporate_entity"], page_size=5)
        ctx.agent_by_title_cache[title] = results[0].get("uri") if results else None
    return ctx.agent_by_title_cache[title]


def find_agent_corporate_by_authority_id(ctx: RunContext, authority_id: str) -> Optional[str]:
    authority_id = norm_cell(authority_id)
    if not authority_id:
        return None
    if authority_id not in ctx.agent_by_authority_cache:
        results = repo_search(ctx.client, ctx.repo_id, f'authority_id:"{authority_id}"', ["agent_corporate_entity"], page_size=5)
        ctx.agent_by_authority_cache[authority_id] = results[0].get("uri") if results else None
    return ctx.agent_by_authority_cache[authority_id]



def normalize_exact_match_text(value: str) -> str:
    return WS_RE.sub(" ", norm_cell(value)).strip()


def find_exact_subject_match(ctx: RunContext, term: str, term_type: str) -> Optional[str]:
    term_norm = normalize_exact_match_text(term)
    term_type_norm = normalize_subject_term_type(term_type)

    results = repo_search(
        ctx.client,
        ctx.repo_id,
        f'title:"{term}"',
        ["subject"],
        page_size=25,
    )

    for result in results:
        uri = result.get("uri")
        if not uri:
            continue
        subj = get_json(ctx.client, uri)
        terms = subj.get("terms") or []
        if len(terms) != 1:
            continue
        subj_term = normalize_exact_match_text(terms[0].get("term", ""))
        subj_type = normalize_subject_term_type(terms[0].get("term_type", ""))
        if subj_term == term_norm and subj_type == term_type_norm:
            return uri

    return None


def find_exact_agent_corporate_match(ctx: RunContext, name: str) -> Optional[str]:
    name_norm = normalize_exact_match_text(name)

    results = repo_search(
        ctx.client,
        ctx.repo_id,
        f'title:"{name}"',
        ["agent_corporate_entity"],
        page_size=25,
    )

    for result in results:
        uri = result.get("uri")
        if not uri:
            continue
        agent = get_json(ctx.client, uri)
        for name_record in agent.get("names") or []:
            primary_name = normalize_exact_match_text(name_record.get("primary_name", ""))
            sort_name = normalize_exact_match_text(name_record.get("sort_name", ""))
            if name_norm and (primary_name == name_norm or sort_name == name_norm):
                return uri

    return None


def create_subject(ctx: RunContext, term: str, term_type: str, source: str, authority_id: str) -> Tuple[str, bool]:
    payload = {
        "jsonmodel_type": "subject",
        "source": normalize_subject_source(source),
        "authority_id": authority_id or "",
        "vocabulary": ctx.vocab_uri,
        "terms": [
            {
                "jsonmodel_type": "term",
                "term": term,
                "term_type": normalize_subject_term_type(term_type),
                "vocabulary": ctx.vocab_uri,
            }
        ],
    }

    resp = ctx.client.post("/subjects", json=payload)
    if resp.ok:
        data = resp.json()
        if "uri" not in data:
            raise RuntimeError(f"Failed creating subject '{term}': {data}")
        uri = data["uri"]
        ctx.subject_by_title_cache[term] = uri
        if authority_id:
            ctx.subject_by_authority_cache[authority_id] = uri
        return uri, True

    if resp.status_code == 400:
        try:
            data = resp.json()
        except Exception:
            data = {}
        conflicting = data.get("error", {}).get("conflicting_record") if isinstance(data, dict) else None
        if conflicting and isinstance(conflicting, list) and conflicting[0]:
            uri = conflicting[0]
            ctx.subject_by_title_cache[term] = uri
            if authority_id:
                ctx.subject_by_authority_cache[authority_id] = uri
            return uri, False

    try:
        detail = resp.json()
    except Exception:
        detail = resp.text
    raise RuntimeError(f"POST /subjects failed with {resp.status_code}: {detail}")


def ensure_subject(ctx: RunContext, term: str, term_type: str, sheet_source: str, authority_id: str = "") -> Tuple[str, bool]:
    existing_uri = find_subject_by_authority_id(ctx, authority_id) if authority_id else None
    if not existing_uri:
        existing_uri = find_exact_subject_match(ctx, term, term_type)

    desired_source = normalize_subject_source(sheet_source)
    if existing_uri:
        subj = get_json(ctx.client, existing_uri)
        changed = False
        if authority_id and (((not ONLY_SET_AUTHORITY_IF_BLANK) or (not subj.get("authority_id"))) and subj.get("authority_id") != authority_id):
            subj["authority_id"] = authority_id
            changed = True
        if not subj.get("source") and desired_source:
            subj["source"] = desired_source
            changed = True
        if changed and not ctx.config.dry_run:
            post_json(ctx.client, existing_uri, subj)
        ctx.subject_by_title_cache[term] = existing_uri
        if authority_id:
            ctx.subject_by_authority_cache[authority_id] = existing_uri
        return existing_uri, False

    return create_subject(ctx, term, term_type, desired_source, authority_id)


def create_agent_corporate(ctx: RunContext, name: str, authority_id: str, name_source: str) -> str:
    payload = {
        "agent_type": "agent_corporate_entity",
        "publish": True,
        "names": [
            {
                "jsonmodel_type": "name_corporate_entity",
                "primary_name": name,
                "sort_name": name,
                "authority_id": authority_id or "",
                "source": name_source or DEFAULT_AGENT_NAME_SOURCE,
                "rules": "local",
            }
        ],
    }
    resp = post_json(ctx.client, "/agents/corporate_entities", payload)
    if "uri" not in resp:
        raise RuntimeError(f"Failed creating corporate agent '{name}': {resp}")
    uri = resp["uri"]
    ctx.agent_by_title_cache[name] = uri
    if authority_id:
        ctx.agent_by_authority_cache[authority_id] = uri
    return uri


def ensure_corporate_agent(ctx: RunContext, name: str, authority_id: str = "") -> Tuple[str, bool]:
    existing_uri = find_agent_corporate_by_authority_id(ctx, authority_id) if authority_id else None
    if not existing_uri:
        existing_uri = find_exact_agent_corporate_match(ctx, name)

    if existing_uri:
        agent = get_json(ctx.client, existing_uri)
        changed = False
        if agent.get("names"):
            name_record = agent["names"][0]
            if authority_id and (((not ONLY_SET_AUTHORITY_IF_BLANK) or (not name_record.get("authority_id"))) and name_record.get("authority_id") != authority_id):
                name_record["authority_id"] = authority_id
                changed = True
            if not name_record.get("source"):
                name_record["source"] = DEFAULT_AGENT_NAME_SOURCE
                changed = True
        if changed and not ctx.config.dry_run:
            post_json(ctx.client, existing_uri, agent)
        ctx.agent_by_title_cache[name] = existing_uri
        if authority_id:
            ctx.agent_by_authority_cache[authority_id] = existing_uri
        return existing_uri, False

    return create_agent_corporate(ctx, name, authority_id, DEFAULT_AGENT_NAME_SOURCE), True


def add_unique_subject_ref(subjects: List[Dict[str, Any]], uri: str) -> bool:
    for subject in subjects:
        if subject.get("ref") == uri:
            return False
    subjects.append({"ref": uri})
    return True


def add_unique_linked_agent(linked_agents: List[Dict[str, Any]], agent_uri: str, role: str) -> bool:
    for linked_agent in linked_agents:
        if linked_agent.get("ref") == agent_uri and linked_agent.get("role") == role:
            return False
    linked_agents.append({"ref": agent_uri, "role": role})
    return True


def safe_add_subject_ref_to_ao(ctx: RunContext, ao_uri: str, subject_uri: str) -> bool:
    if ctx.config.dry_run:
        ao = ctx.get_ao_json(ao_uri)
    else:
        ao = ctx.get_fresh_ao_json(ao_uri)

    ao.setdefault("subjects", [])
    normalized_subjects: List[Dict[str, Any]] = []
    for subject in ao["subjects"]:
        if isinstance(subject, str):
            normalized_subjects.append({"ref": subject})
        elif isinstance(subject, dict) and subject.get("ref"):
            normalized_subjects.append(subject)
    ao["subjects"] = normalized_subjects
    changed = add_unique_subject_ref(ao["subjects"], subject_uri)
    if changed:
        ctx.save_ao_json(ao_uri, ao)
    return changed


def safe_add_linked_agent_to_ao(ctx: RunContext, ao_uri: str, agent_uri: str, role: str) -> bool:
    if ctx.config.dry_run:
        ao = ctx.get_ao_json(ao_uri)
    else:
        ao = ctx.get_fresh_ao_json(ao_uri)

    ao.setdefault("linked_agents", [])
    changed = add_unique_linked_agent(ao["linked_agents"], agent_uri, role)
    if changed:
        ctx.save_ao_json(ao_uri, ao)
    return changed


def write_csv(path: Path, rows: List[Dict[str, Any]], fieldnames: List[str]) -> None:
    with path.open("w", newline="", encoding="utf-8") as fh:
        writer = csv.DictWriter(fh, fieldnames=fieldnames)
        writer.writeheader()
        for row in rows:
            writer.writerow({k: row.get(k, "") for k in fieldnames})


def process_top_container_step(ctx: RunContext, row_index: int, row: pd.Series) -> Tuple[Optional[str], Optional[str]]:
    eadid = norm_cell(row.get(COL_EADID))
    component_id = norm_cell(row.get(COL_COMPONENT_ID))
    tc_val = norm_cell(row.get(COL_TOP_CONTAINER))

    if not (eadid and component_id and tc_val):
        ctx.top_container_rows.append(
            {
                "status": "SKIPPED",
                "row_index": row_index,
                "ead_id": eadid,
                "component_id": component_id,
                "top_container_type": DEFAULT_TC_TYPE,
                "top_container_indicator": tc_val,
                "message": "Missing EAD ID, Component Unique Identifier, or Top Container",
            }
        )
        return None, None

    res_uri = ctx.get_resource_uri(eadid)
    if not res_uri:
        ctx.top_container_rows.append(
            {
                "status": "FAILED",
                "row_index": row_index,
                "ead_id": eadid,
                "component_id": component_id,
                "top_container_type": DEFAULT_TC_TYPE,
                "top_container_indicator": tc_val,
                "message": f"FAILED_RESOURCE_LOOKUP: Resource not found for ead_id={eadid}",
            }
        )
        return None, None

    ao_uri = ctx.get_archival_object_uri(res_uri, component_id)
    if not ao_uri:
        ctx.top_container_rows.append(
            {
                "status": "FAILED",
                "row_index": row_index,
                "ead_id": eadid,
                "component_id": component_id,
                "resource_uri": res_uri,
                "resource_api_url": api_url(ctx.baseurl, res_uri),
                "resource_ui_url": ui_url(ctx.baseurl, res_uri),
                "top_container_type": DEFAULT_TC_TYPE,
                "top_container_indicator": tc_val,
                "message": f'FAILED_AO_LOOKUP: Could not find archival object by component_id="{component_id}"',
            }
        )
        return None, None

    tc_uri, created_tc = get_or_create_top_container(ctx, DEFAULT_TC_TYPE, tc_val)
    if not tc_uri:
        ctx.top_container_rows.append(
            {
                "status": "FAILED",
                "row_index": row_index,
                "ead_id": eadid,
                "component_id": component_id,
                "resource_uri": res_uri,
                "resource_api_url": api_url(ctx.baseurl, res_uri),
                "resource_ui_url": ui_url(ctx.baseurl, res_uri),
                "archival_object_uri": ao_uri,
                "archival_object_api_url": api_url(ctx.baseurl, ao_uri),
                "archival_object_ui_url": ui_url(ctx.baseurl, ao_uri),
                "top_container_type": DEFAULT_TC_TYPE,
                "top_container_indicator": tc_val,
                "message": "FAILED_TC_LOOKUP: Could not create/find top container",
            }
        )
        return ao_uri, None

    if created_tc:
        ctx.top_container_rows.append(
            {
                "status": "CREATED_TC",
                "row_index": row_index,
                "ead_id": eadid,
                "component_id": component_id,
                "resource_uri": res_uri,
                "resource_api_url": api_url(ctx.baseurl, res_uri),
                "resource_ui_url": ui_url(ctx.baseurl, res_uri),
                "archival_object_uri": ao_uri,
                "archival_object_api_url": api_url(ctx.baseurl, ao_uri),
                "archival_object_ui_url": ui_url(ctx.baseurl, ao_uri),
                "top_container_type": DEFAULT_TC_TYPE,
                "top_container_indicator": tc_val,
                "top_container_uri": tc_uri,
                "top_container_api_url": api_url(ctx.baseurl, tc_uri),
                "top_container_ui_url": ui_url(ctx.baseurl, tc_uri),
                "message": "Top container created",
            }
        )

    changed, msg = link_top_container_to_archival_object(ctx, ao_uri, tc_uri)
    ctx.top_container_rows.append(
        {
            "status": "UPDATED_AO" if changed else "SKIPPED",
            "row_index": row_index,
            "ead_id": eadid,
            "component_id": component_id,
            "resource_uri": res_uri,
            "resource_api_url": api_url(ctx.baseurl, res_uri),
            "resource_ui_url": ui_url(ctx.baseurl, res_uri),
            "archival_object_uri": ao_uri,
            "archival_object_api_url": api_url(ctx.baseurl, ao_uri),
            "archival_object_ui_url": ui_url(ctx.baseurl, ao_uri),
            "top_container_type": DEFAULT_TC_TYPE,
            "top_container_indicator": tc_val,
            "top_container_uri": tc_uri,
            "top_container_api_url": api_url(ctx.baseurl, tc_uri),
            "top_container_ui_url": ui_url(ctx.baseurl, tc_uri),
            "message": msg,
        }
    )
    return ao_uri, tc_uri


def run_location_step(ctx: RunContext, df: pd.DataFrame) -> None:
    work = df[[COL_TOP_CONTAINER, COL_LOCATION]].copy()
    work[COL_TOP_CONTAINER] = work[COL_TOP_CONTAINER].astype(str).str.strip()
    work[COL_LOCATION] = work[COL_LOCATION].astype(str).str.strip()
    work = work[(work[COL_TOP_CONTAINER] != "") & (work[COL_LOCATION] != "")]
    work = work.drop_duplicates()

    if work.empty:
        print("\nNo non-blank unique top container / location pairs to process for locations step.")
        return

    work_records: List[Dict[str, Any]] = []
    for row_index, tc_val, raw_location in work[[COL_TOP_CONTAINER, COL_LOCATION]].itertuples(index=True, name=None):
        work_records.append(
            {
                "row_index": int(row_index),
                "top_container_indicator": str(tc_val).strip(),
                "raw_location": str(raw_location).strip(),
                "normalized_location": normalize_location_string(raw_location),
            }
        )

    print(f"\nUnique TC/location pairs to process: {len(work_records)}")

    unique_raw_locations = sorted({r["raw_location"] for r in work_records})
    parsed_location_cache: Dict[str, Tuple[Optional[Dict[str, str]], Optional[str]]] = {
        raw_location: parse_location_string(raw_location) for raw_location in unique_raw_locations
    }

    needed_tc_keys: Set[TopContainerKey] = {
        TopContainerKey(tc_type=DEFAULT_TC_TYPE, indicator=r["top_container_indicator"])
        for r in work_records
        if r["top_container_indicator"]
    }
    needed_location_keys: Set[LocationKey] = set()
    for parsed, err in parsed_location_cache.values():
        if parsed:
            needed_location_keys.add(make_location_key_from_parsed(parsed))

    print("\nLoading needed top container lookup...")
    tc_lookup = load_needed_top_container_lookup(ctx, needed_tc_keys)
    print("\nLoading needed location lookup...")
    location_lookup = load_needed_location_lookup(ctx, needed_location_keys)

    records_by_tc: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for record in work_records:
        records_by_tc[record["top_container_indicator"]].append(record)

    total_tcs = len(records_by_tc)
    for tc_counter, (tc_val, records) in enumerate(records_by_tc.items(), start=1):
        if tc_counter % PROGRESS_EVERY == 0 or tc_counter == total_tcs:
            print(f"Processing top container group {tc_counter}/{total_tcs}...")

        tc_uri = tc_lookup.get((DEFAULT_TC_TYPE, tc_val))
        if not tc_uri:
            for record in records:
                ctx.location_rows.append(
                    {
                        "row_index": record["row_index"],
                        "top_container_type": DEFAULT_TC_TYPE,
                        "top_container_indicator": tc_val,
                        "raw_location": record["raw_location"],
                        "normalized_location": record["normalized_location"],
                        "status": "FAILED_TC_NOT_FOUND",
                        "message": f"Top container not found in loaded lookup for type={DEFAULT_TC_TYPE}, indicator={tc_val}",
                    }
                )
            continue

        tc = ctx.get_tc_json(tc_uri)
        existing_location_refs = get_existing_location_refs(tc)
        pending_success_rows: List[Dict[str, Any]] = []
        changed_this_tc = False

        for record in records:
            row_index = record["row_index"]
            raw_location = record["raw_location"]
            normalized_location = record["normalized_location"]
            base = {
                "row_index": row_index,
                "top_container_type": DEFAULT_TC_TYPE,
                "top_container_indicator": tc_val,
                "raw_location": raw_location,
                "normalized_location": normalized_location,
                "top_container_uri": tc_uri,
                "top_container_api_url": api_url(ctx.baseurl, tc_uri),
                "top_container_ui_url": ui_url(ctx.baseurl, tc_uri),
            }

            parsed, parse_error = parsed_location_cache[raw_location]
            if not parsed:
                ctx.weird_location_rows.append(
                    {
                        "row_index": row_index,
                        "top_container_indicator": tc_val,
                        "raw_location": raw_location,
                        "normalized_location": normalized_location,
                        "reason": parse_error,
                    }
                )
                ctx.location_rows.append({**base, "status": "WEIRD_SKIPPED", "message": parse_error})
                continue

            location_uri = location_lookup.get(make_location_key_from_parsed(parsed))
            if not location_uri:
                reason = "Parsed OK, but no matching ArchivesSpace location found in direct record lookup"
                ctx.weird_location_rows.append(
                    {
                        "row_index": row_index,
                        "top_container_indicator": tc_val,
                        "raw_location": raw_location,
                        "normalized_location": normalized_location,
                        "reason": reason,
                    }
                )
                ctx.location_rows.append({**base, "status": "FAILED_LOCATION_NOT_FOUND", "message": reason})
                continue

            if location_uri in existing_location_refs:
                ctx.location_rows.append(
                    {
                        **base,
                        "status": "SKIPPED",
                        "location_uri": location_uri,
                        "location_api_url": api_url(ctx.baseurl, location_uri),
                        "location_ui_url": ui_url(ctx.baseurl, location_uri),
                        "message": "Top container already linked to this location",
                    }
                )
                continue

            append_container_location(tc, location_uri)
            existing_location_refs.add(location_uri)
            changed_this_tc = True
            pending_success_rows.append(
                {
                    **base,
                    "location_uri": location_uri,
                    "location_api_url": api_url(ctx.baseurl, location_uri),
                    "location_ui_url": ui_url(ctx.baseurl, location_uri),
                }
            )

        if not changed_this_tc:
            continue

        if ctx.config.dry_run:
            for row in pending_success_rows:
                ctx.location_rows.append({**row, "status": "DRY_RUN_WOULD_UPDATE_TC", "message": "DRY_RUN: would append container_location"})
            ctx.tc_json_cache[tc_uri] = tc
            continue

        try:
            post_json(ctx.client, tc_uri, tc)
            saved_tc = get_json(ctx.client, tc_uri)
            saved_refs = get_existing_location_refs(saved_tc)
            ctx.tc_json_cache[tc_uri] = saved_tc
            for row in pending_success_rows:
                if row["location_uri"] in saved_refs:
                    ctx.location_rows.append({**row, "status": "UPDATED_TC_VERIFIED", "message": "Appended container_location and verified by re-GET"})
                else:
                    ctx.location_rows.append({**row, "status": "FAILED_VERIFY", "message": "POST succeeded but re-GET did not show the expected location ref"})
        except Exception as exc:
            for row in pending_success_rows:
                ctx.location_rows.append({**row, "status": "FAILED_POST", "message": f"POST failed for top container {tc_uri}: {exc}"})


def process_subjects_agents_step(
    ctx: RunContext,
    df: pd.DataFrame,
    ao_uri_by_row: Dict[int, Optional[str]],
    subject_indices: List[int],
    corp_indices: List[int],
) -> None:
    for idx in range(len(df)):
        row = df.iloc[idx].copy()
        eadid = norm_cell(row.get(COL_EADID))
        component_id = norm_cell(row.get(COL_COMPONENT_ID))

        if not eadid or not component_id:
            ctx.reconcile_rows.append({"status": "SKIPPED", "row_index": idx, "ead_id": eadid, "component_id": component_id, "message": "Missing EAD ID or Component Unique Identifier"})
            continue

        ao_uri = ao_uri_by_row.get(idx)
        if not ao_uri:
            resource_uri = ctx.get_resource_uri(eadid)
            if resource_uri:
                ao_uri = ctx.get_archival_object_uri(resource_uri, component_id)

        if not ao_uri:
            ctx.reconcile_rows.append({"status": "FAILED", "row_index": idx, "ead_id": eadid, "component_id": component_id, "message": f"Archival Object not found for component_id='{component_id}'"})
            continue

        created_subjects = 0
        linked_subjects = 0
        created_agents = 0
        linked_agents = 0

        for i in subject_indices:
            term = norm_cell(row.get(f"Subject ({i}) Term"))
            if not term:
                continue
            term_type = norm_cell(row.get(f"Subject ({i}) Type")) or DEFAULT_SUBJECT_TERM_TYPE
            sheet_source = norm_cell(row.get(f"Subject ({i}) Source")) or DEFAULT_SUBJECT_SOURCE
            authority_id = norm_cell(row.get(SUBJECT_AUTHORITY_COL_FMT.format(n=i)))

            if ctx.config.dry_run:
                subj_uri = find_subject_by_authority_id(ctx, authority_id) if authority_id else None
                if not subj_uri:
                    subj_uri = find_exact_subject_match(ctx, term, term_type)
                created = subj_uri is None
                if created:
                    subj_uri = f"/subjects/DRY_RUN_{i}_{idx}"
            else:
                subj_uri, created = ensure_subject(ctx, term, term_type, sheet_source, authority_id)

            if created:
                created_subjects += 1
            if safe_add_subject_ref_to_ao(ctx, ao_uri, subj_uri):
                linked_subjects += 1

        for i in corp_indices:
            name = norm_cell(row.get(f"Corporate Agent header string({i})"))
            if not name:
                continue
            role = normalize_role(row.get(f"Corporate Agent Role({i})"))
            authority_id = norm_cell(row.get(CORP_AGENT_AUTHORITY_COL_FMT.format(n=i)))

            if ctx.config.dry_run:
                agent_uri = find_agent_corporate_by_authority_id(ctx, authority_id) if authority_id else None
                if not agent_uri:
                    agent_uri = find_exact_agent_corporate_match(ctx, name)
                created = agent_uri is None
                if created:
                    agent_uri = f"/agents/corporate_entities/DRY_RUN_{i}_{idx}"
            else:
                agent_uri, created = ensure_corporate_agent(ctx, name, authority_id)

            if created:
                created_agents += 1
            if safe_add_linked_agent_to_ao(ctx, ao_uri, agent_uri, role):
                linked_agents += 1

        ctx.reconcile_rows.append(
            {
                "status": "OK",
                "row_index": idx,
                "ead_id": eadid,
                "component_id": component_id,
                "archival_object_uri": ao_uri,
                "archival_object_api_url": api_url(ctx.baseurl, ao_uri),
                "archival_object_ui_url": ui_url(ctx.baseurl, ao_uri),
                "subjects_linked": linked_subjects,
                "subjects_created": created_subjects,
                "agents_linked": linked_agents,
                "agents_created": created_agents,
                "message": (
                    f"{'DRY RUN' if ctx.config.dry_run else 'UPDATED'} {ao_uri}: "
                    f"+{linked_subjects} subjects (+{created_subjects} created), "
                    f"+{linked_agents} corporate linked_agents (+{created_agents} created)"
                ),
            }
        )


def parse_args(argv: List[str]) -> RuntimeConfig:
    parser = argparse.ArgumentParser(description="Run the combined production-safe ArchivesSpace updater.")
    parser.add_argument("input_xlsx", help="Path to the input spreadsheet")
    parser.add_argument("--dry-run", action="store_true", help="Do not write changes to ArchivesSpace")
    parser.add_argument("--skip-top-containers", action="store_true", help="Skip top container creation/linking")
    parser.add_argument("--skip-locations", action="store_true", help="Skip location attachment")
    parser.add_argument("--skip-subjects-agents", action="store_true", help="Skip subject and corporate agent creation/linking")
    parser.add_argument("--report-prefix", default="combined_aspace_production", help="Prefix for output files")
    parser.add_argument("--no-persistent-caches", action="store_true", help="Do not read/write lookup cache JSON files")
    parser.add_argument("--tc-cache-path", default=None, help="Optional top container lookup cache path")
    parser.add_argument("--location-cache-path", default="cache_location_lookup.json", help="Location lookup cache path")
    args = parser.parse_args(argv)

    input_path = Path(args.input_xlsx).expanduser().resolve()
    tc_cache_path = Path(args.tc_cache_path) if args.tc_cache_path else Path(f"cache_top_container_lookup_repo_2_{DEFAULT_TC_TYPE}.json")
    location_cache_path = Path(args.location_cache_path)

    return RuntimeConfig(
        input_path=input_path,
        dry_run=bool(args.dry_run),
        do_top_containers=not args.skip_top_containers,
        do_locations=not args.skip_locations,
        do_reconcile=not args.skip_subjects_agents,
        report_prefix=str(args.report_prefix),
        use_persistent_lookup_caches=not args.no_persistent_caches,
        tc_lookup_cache_path=tc_cache_path,
        location_lookup_cache_path=location_cache_path,
    )


def ensure_required_columns(df: pd.DataFrame, required: List[str]) -> List[str]:
    return [col for col in required if col not in df.columns]


def main(argv: Optional[List[str]] = None) -> int:
    config = parse_args(argv or sys.argv[1:])

    if not config.input_path.exists():
        print(f"Input file not found: {config.input_path}", file=sys.stderr)
        return 2

    secrets_path = Path(__file__).parent / "secrets.json"
    if not secrets_path.exists():
        print(f"Missing secrets.json at {secrets_path}", file=sys.stderr)
        return 2

    secrets = load_secrets(secrets_path)

    if config.tc_lookup_cache_path.name.startswith("cache_top_container_lookup_repo_2_"):
        config.tc_lookup_cache_path = config.tc_lookup_cache_path.with_name(
            f"cache_top_container_lookup_repo_{secrets.repository}_{DEFAULT_TC_TYPE}.json"
        )

    client = connect_aspace(secrets)
    ctx = RunContext(client, secrets, config)

    df = pd.read_excel(config.input_path, dtype=str, keep_default_na=False).fillna("")

    required = [COL_EADID, COL_COMPONENT_ID]
    if config.do_top_containers:
        required.append(COL_TOP_CONTAINER)
    if config.do_locations:
        required.extend([COL_TOP_CONTAINER, COL_LOCATION])

    missing = ensure_required_columns(df, sorted(set(required)))
    if missing:
        print(f"Spreadsheet missing expected columns: {missing}", file=sys.stderr)
        print(f"Found columns: {list(df.columns)}", file=sys.stderr)
        return 2

    subject_indices = discover_indices(list(df.columns), SUBJECT_TERM_RE)
    corp_indices = discover_indices(list(df.columns), CORP_AGENT_NAME_RE)

    if config.do_reconcile:
        for i in subject_indices:
            col = SUBJECT_AUTHORITY_COL_FMT.format(n=i)
            if col not in df.columns:
                df[col] = ""
        for i in corp_indices:
            col = CORP_AGENT_AUTHORITY_COL_FMT.format(n=i)
            if col not in df.columns:
                df[col] = ""

    print("\n--- Preflight ---")
    print(f"Input spreadsheet: {config.input_path}")
    print(f"Repository: {secrets.repository}")
    print(f"Dry run: {config.dry_run}")
    print(f"Top containers step: {config.do_top_containers}")
    print(f"Locations step: {config.do_locations}")
    print(f"Subjects and agents step: {config.do_reconcile}")
    print(f"Persistent lookup caches: {config.use_persistent_lookup_caches}")
    if config.use_persistent_lookup_caches:
        print(f"Top container cache path: {config.tc_lookup_cache_path}")
        print(f"Location cache path: {config.location_lookup_cache_path}")

    overall_start = time.time()
    ao_uri_by_row: Dict[int, Optional[str]] = {}

    if config.do_top_containers:
        print("\nRunning top container step...")
        for idx in range(len(df)):
            row = df.iloc[idx].copy()
            try:
                ao_uri, _ = process_top_container_step(ctx, idx, row)
                ao_uri_by_row[idx] = ao_uri
            except Exception as exc:
                ao_uri_by_row[idx] = None
                ctx.top_container_rows.append({"status": "ERROR", "row_index": idx, "message": str(exc)})
                print(f"ERROR top container step row {idx}: {exc}")
            df.iloc[idx] = row

    if config.do_locations:
        print("\nRunning location step...")
        run_location_step(ctx, df)

    if config.do_reconcile:
        print("\nRunning subjects/agents step...")
        process_subjects_agents_step(ctx, df, ao_uri_by_row, subject_indices, corp_indices)

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_base = f"{config.report_prefix}_{ts}"

    enriched_xlsx = config.input_path.with_name(f"{out_base}_enriched.xlsx")
    df.to_excel(enriched_xlsx, index=False)

    if config.do_top_containers:
        write_csv(
            config.input_path.with_name(f"{out_base}_top_containers.csv"),
            ctx.top_container_rows,
            [
                "status", "row_index", "ead_id", "component_id", "resource_uri", "resource_api_url", "resource_ui_url",
                "archival_object_uri", "archival_object_api_url", "archival_object_ui_url", "top_container_type",
                "top_container_indicator", "top_container_uri", "top_container_api_url", "top_container_ui_url", "message",
            ],
        )

    if config.do_locations:
        write_csv(
            config.input_path.with_name(f"{out_base}_locations.csv"),
            ctx.location_rows,
            [
                "status", "row_index", "top_container_type", "top_container_indicator", "raw_location", "normalized_location",
                "top_container_uri", "top_container_api_url", "top_container_ui_url", "location_uri", "location_api_url",
                "location_ui_url", "message",
            ],
        )
        pd.DataFrame(ctx.weird_location_rows).to_excel(
            config.input_path.with_name(f"{out_base}_weird_locations.xlsx"),
            index=False,
        )

    if config.do_reconcile:
        write_csv(
            config.input_path.with_name(f"{out_base}_subjects_agents.csv"),
            ctx.reconcile_rows,
            [
                "status", "row_index", "ead_id", "component_id", "archival_object_uri", "archival_object_api_url",
                "archival_object_ui_url", "subjects_linked", "subjects_created", "agents_linked", "agents_created",
                "message",
            ],
        )

    elapsed = time.time() - overall_start
    print("\n--- Summary ---")
    print(f"Rows processed: {len(df)}")
    print(f"Elapsed seconds: {elapsed:.2f}")
    print(f"Enriched spreadsheet: {enriched_xlsx}")
    if config.do_top_containers:
        print(f"Top container report rows: {len(ctx.top_container_rows)}")
    if config.do_locations:
        print(f"Location report rows: {len(ctx.location_rows)}")
        print(f"Weird location rows: {len(ctx.weird_location_rows)}")
    if config.do_reconcile:
        print(f"Subjects/agents report rows: {len(ctx.reconcile_rows)}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

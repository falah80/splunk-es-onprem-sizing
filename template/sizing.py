"""Sizing math for the Splunk Enterprise and Enterprise Security CMP template.

The formulas match the online calculator and the version 2 workbook.
Inputs are data. They are never evaluated as code.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field

SCHEMA = "splunk-es-cmp-sizing/1"
NVME_SIZES = (1.92, 3.84, 7.68, 15.36, 30.72, 61.44)
INDEXER_CORES = (12, 24, 48)
INDEXER_TIER = {12: "Minimum", 24: "Mid-range", 48: "High-performance"}
MAX_JSON_BYTES = 64 * 1024

_REQUIRED = (
    "ingest", "rate", "spares", "failures", "sizeFromBase",
    "hotDays", "coldDays", "frozenDays", "frozenCopies", "rf", "sf",
    "rawPct", "tsidxPct", "dmaFactor", "dmaDays", "dmaTimesSf", "frozenTsidx",
    "fillPct", "nvmeTb", "nvmeCount", "coldStep", "frozenStep",
    "iopsMin", "iopsTarget", "idxCores", "idxRam",
    "esMode", "esCount", "esCores", "esRam",
    "ahMode", "ahCount", "ahCores", "ahRam",
    "cmCount", "cmCores", "cmRam",
    "depCount", "depCores", "depRam",
    "lmCount", "lmCores", "lmRam",
    "dsCount", "dsCores", "dsRam",
)
_OPTIONAL = ("schema", "enterpriseVersion", "esVersion", "customer", "prepared", "site", "downloadedAt")
SITES = ("single-site", "multi-site")


class InputError(ValueError):
    """The calculator file is not a usable sizing input."""


def excel_roundup(number):
    """Excel ROUNDUP for a finite number: away from zero."""
    if isinstance(number, bool) or not isinstance(number, (int, float)):
        raise InputError("A sizing total was not a number.")
    value = float(number)
    if not math.isfinite(value):
        raise InputError("A sizing total was not a finite number.")
    adjusted = 0.0 if abs(value) < 1e-10 else value
    if adjusted < 0:
        return int(math.floor(adjusted))
    return int(math.ceil(adjusted - 1e-9))


def _fail(message):
    raise InputError(message)


def _number(value, name, low, high):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        _fail(f"{name} must be a number.")
    number = float(value)
    if not math.isfinite(number) or number < low or number > high:
        _fail(f"{name} must be between {low} and {high}.")
    return number


def _whole(value, name, low, high):
    number = _number(value, name, low, high)
    if abs(number - round(number)) > 1e-9:
        _fail(f"{name} must be a whole number.")
    return int(round(number))


def _flag(value, name):
    if isinstance(value, bool):
        return value
    if isinstance(value, str) and value.strip().lower() in ("yes", "no"):
        return value.strip().lower() == "yes"
    _fail(f"{name} must be yes or no.")


def _mode(value, name):
    if not isinstance(value, str):
        _fail(f"{name} must be Single instance or Clustered.")
    text = value.strip().lower()
    if text in ("single", "single instance"):
        return "single"
    if text in ("cluster", "clustered"):
        return "cluster"
    _fail(f"{name} must be Single instance or Clustered.")


def _version(value, name, default):
    if value is None:
        return default
    if not isinstance(value, str):
        _fail(f"{name} must be a version such as {default}.")
    text = value.strip()
    parts = text.split(".")
    if not text or len(text) > 16 or not 1 <= len(parts) <= 3:
        _fail(f"{name} must be a version such as {default}.")
    if any(not part.isdigit() or len(part) > 4 for part in parts):
        _fail(f"{name} must be a version such as {default}.")
    return text


def downloaded_at(value):
    """Clock stamp written into the calculator JSON. It is not used as a path."""
    if value is None or value == "":
        return ""
    if not isinstance(value, str):
        _fail("downloadedAt must be a date and time.")
    import re
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}-\d{4}", value) is None:
        _fail("downloadedAt must be YYYY-MM-DD-HHMM.")
    year, month, day, clock = value.split("-")
    hour, minute = int(clock[:2]), int(clock[2:])
    from datetime import datetime
    try:
        datetime(int(year), int(month), int(day), hour, minute)
    except ValueError:
        _fail("downloadedAt must be a real date and time.")
    return value


def site_name(value):
    """The calculator page is the only source of single-site or multi-site."""
    if value is None or value == "":
        return "single-site"
    if not isinstance(value, str):
        _fail("site must be single-site or multi-site.")
    text = value.strip().lower().replace(" ", "-")
    if text in SITES:
        return text
    _fail("site must be single-site or multi-site.")


def _customer(value):
    if value is None or value == "":
        return ""
    if not isinstance(value, str):
        _fail("customer must be text.")
    text = " ".join(value.split())
    if len(text) > 80:
        _fail("customer must be 80 characters or fewer.")
    allowed = set("abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 .,&'()-/")
    if any(char not in allowed for char in text):
        _fail("customer may contain letters, numbers, and simple punctuation only.")
    return text


def _date(value):
    if value is None or value == "":
        return None
    if not isinstance(value, str) or len(value) != 10:
        _fail("prepared must be a date in YYYY-MM-DD form.")
    year, month, day = value.split("-") if value.count("-") == 2 else ("", "", "")
    if not (year.isdigit() and month.isdigit() and day.isdigit()):
        _fail("prepared must be a date in YYYY-MM-DD form.")
    from datetime import date
    try:
        return date(int(year), int(month), int(day))
    except ValueError:
        _fail("prepared must be a real date.")


def _nvme(value):
    number = _number(value, "nvmeTb", 0.1, 200)
    for allowed in NVME_SIZES:
        if abs(number - allowed) < 0.001:
            return allowed
    _fail("nvmeTb must be one of 1.92, 3.84, 7.68, 15.36, 30.72, 61.44.")


def normalize(payload):
    """Return a plain dict of calculator inputs. Rejects anything else."""
    if not isinstance(payload, dict):
        _fail("The calculator file must be a JSON object.")
    unknown = sorted(set(payload) - set(_REQUIRED) - set(_OPTIONAL))
    if unknown:
        _fail("Unknown input: " + ", ".join(unknown) + ".")
    missing = [key for key in _REQUIRED if key not in payload]
    if missing:
        _fail("Missing input: " + ", ".join(missing) + ".")

    data = {
        "schema": SCHEMA,
        "enterpriseVersion": _version(payload.get("enterpriseVersion"), "enterpriseVersion", "10.5"),
        "esVersion": _version(payload.get("esVersion"), "esVersion", "8.8"),
        "customer": _customer(payload.get("customer")),
        "prepared": _date(payload.get("prepared")),
        "site": site_name(payload.get("site")),
        "downloadedAt": downloaded_at(payload.get("downloadedAt")),
        "ingest": _number(payload["ingest"], "ingest", 0.01, 100000),
        "rate": _number(payload["rate"], "rate", 1, 1000),
        "spares": _whole(payload["spares"], "spares", 0, 100),
        "failures": _whole(payload["failures"], "failures", 0, 50),
        "sizeFromBase": _flag(payload["sizeFromBase"], "sizeFromBase"),
        "hotDays": _whole(payload["hotDays"], "hotDays", 0, 3650),
        "coldDays": _whole(payload["coldDays"], "coldDays", 0, 3650),
        "frozenDays": _whole(payload["frozenDays"], "frozenDays", 0, 3650),
        "frozenCopies": _whole(payload["frozenCopies"], "frozenCopies", 1, 5),
        "rf": _whole(payload["rf"], "rf", 1, 10),
        "sf": _whole(payload["sf"], "sf", 1, 10),
        "raw": _number(payload["rawPct"], "rawPct", 0.1, 100) / 100,
        "tsidx": _number(payload["tsidxPct"], "tsidxPct", 0.1, 100) / 100,
        "dmaFactor": _number(payload["dmaFactor"], "dmaFactor", 0, 20),
        "dmaDays": _whole(payload["dmaDays"], "dmaDays", 0, 3650),
        "dmaTimesSf": _flag(payload["dmaTimesSf"], "dmaTimesSf"),
        "frozenTsidx": _flag(payload["frozenTsidx"], "frozenTsidx"),
        "fill": _number(payload["fillPct"], "fillPct", 1, 100) / 100,
        "nvmeTb": _nvme(payload["nvmeTb"]),
        "nvmeCount": _whole(payload["nvmeCount"], "nvmeCount", 2, 64),
        "coldStep": _number(payload["coldStep"], "coldStep", 0.1, 1000),
        "frozenStep": _number(payload["frozenStep"], "frozenStep", 0.1, 1000),
        "iopsMin": _whole(payload["iopsMin"], "iopsMin", 1, 1000000),
        "iopsTarget": _whole(payload["iopsTarget"], "iopsTarget", 1, 1000000),
        "idxCores": _whole(payload["idxCores"], "idxCores", 12, 48),
        "idxRam": _whole(payload["idxRam"], "idxRam", 1, 4096),
        "esMode": _mode(payload["esMode"], "esMode"),
        "esCount": _whole(payload["esCount"], "esCount", 0, 51),
        "esCores": _whole(payload["esCores"], "esCores", 1, 256),
        "esRam": _whole(payload["esRam"], "esRam", 1, 4096),
        "ahMode": _mode(payload["ahMode"], "ahMode"),
        "ahCount": _whole(payload["ahCount"], "ahCount", 0, 51),
        "ahCores": _whole(payload["ahCores"], "ahCores", 1, 256),
        "ahRam": _whole(payload["ahRam"], "ahRam", 1, 4096),
        "cmCount": _whole(payload["cmCount"], "cmCount", 0, 20),
        "cmCores": _whole(payload["cmCores"], "cmCores", 1, 256),
        "cmRam": _whole(payload["cmRam"], "cmRam", 1, 4096),
        "depCount": _whole(payload["depCount"], "depCount", 0, 20),
        "depCores": _whole(payload["depCores"], "depCores", 1, 256),
        "depRam": _whole(payload["depRam"], "depRam", 1, 4096),
        "lmCount": _whole(payload["lmCount"], "lmCount", 0, 20),
        "lmCores": _whole(payload["lmCores"], "lmCores", 1, 256),
        "lmRam": _whole(payload["lmRam"], "lmRam", 1, 4096),
        "dsCount": _whole(payload["dsCount"], "dsCount", 0, 20),
        "dsCores": _whole(payload["dsCores"], "dsCores", 1, 256),
        "dsRam": _whole(payload["dsRam"], "dsRam", 1, 4096),
    }
    if data["idxCores"] not in INDEXER_CORES:
        _fail("idxCores must be 12, 24, or 48.")
    # Single instance always counts as one host, matching the calculator lock.
    if data["esMode"] == "single":
        data["esCount"] = 1
    if data["ahMode"] == "single":
        data["ahCount"] = 1
    data["rawPct"] = data["raw"] * 100
    data["tsidxPct"] = data["tsidx"] * 100
    data["fillPct"] = data["fill"] * 100
    return data


def _frozen_buy(ingest, fraction, days, fill, step, copies):
    data = ingest * fraction * days / 1000
    provision = data / fill if fill else None
    if provision is None or step <= 0:
        return data, None, None, None
    one = excel_roundup(provision / step) * step
    return data, provision, one, one * copies


@dataclass
class Sizing:
    raw: dict
    base: int
    indexers: int
    per_up: float
    per_one: float
    per_fail: float
    gb_per_day: float
    hot_index: float
    dma: float
    hot_total: float
    cold: float
    online: float
    frozen_data: float
    frozen_provision: float
    frozen_one: float
    frozen_all: float
    full_frozen_one: float
    full_frozen_all: float
    sizing_peers: int
    survivors: int
    hot_required: float
    raid_usable: float
    hot_fits: bool
    min_drives: int
    cold_required: float
    cold_lun: float
    nvme_drives: int
    nvme_raw: float
    nvme_usable: float
    san: float
    steady_hot: float
    steady_cold: float
    fail_hot: float
    fail_cold: float
    servers: int
    cores: int
    ram: int
    checks: list = field(default_factory=list)

    @property
    def ready(self):
        return all(ok for _, ok, _ in self.checks)

    @property
    def tier(self):
        return INDEXER_TIER[self.raw["idxCores"]]

    @property
    def vcpu(self):
        return self.raw["idxCores"] * 2

    @property
    def mbps(self):
        return self.raw["ingest"] * 8000 / 86400

    @property
    def rated_capacity(self):
        return self.indexers * self.raw["rate"]

    @property
    def failure_capacity(self):
        remaining = self.indexers - self.raw["failures"]
        return remaining * self.raw["rate"] if remaining > 0 else 0


def calculate(payload):
    p = normalize(payload)
    base = excel_roundup(p["ingest"] / p["rate"])
    indexers = base + p["spares"]
    per_up = p["ingest"] / indexers if indexers else float("nan")
    per_one = p["ingest"] / (indexers - 1) if indexers > 1 else float("nan")
    per_fail = p["ingest"] / (indexers - p["failures"]) if indexers > p["failures"] else float("nan")
    gb_per_day = p["ingest"] * (p["raw"] * p["rf"] + p["tsidx"] * p["sf"])
    hot_index = gb_per_day * p["hotDays"] / 1000
    dma = p["ingest"] * p["dmaFactor"] * (p["dmaDays"] / 365) / 1000
    if p["dmaTimesSf"]:
        dma *= p["sf"]
    hot_total = hot_index + dma
    cold = gb_per_day * p["coldDays"] / 1000
    frozen_fraction = p["raw"] + p["tsidx"] if p["frozenTsidx"] else p["raw"]
    frozen_data, frozen_provision, frozen_one, frozen_all = _frozen_buy(
        p["ingest"], frozen_fraction, p["frozenDays"], p["fill"], p["frozenStep"], p["frozenCopies"]
    )
    _, _, full_one, full_all = _frozen_buy(
        p["ingest"], p["raw"] + p["tsidx"], p["frozenDays"], p["fill"], p["frozenStep"], p["frozenCopies"]
    )
    sizing_peers = base if p["sizeFromBase"] else indexers
    survivors = sizing_peers - p["failures"]
    hot_survivor = hot_total / survivors if survivors >= 1 else float("nan")
    hot_required = hot_survivor / p["fill"] if survivors >= 1 else float("nan")
    raid_usable = p["nvmeCount"] * p["nvmeTb"] / 2
    hot_fits = math.isfinite(hot_required) and raid_usable >= hot_required - 1e-6
    min_drives = 0
    if p["nvmeTb"] > 0 and math.isfinite(hot_required):
        min_drives = excel_roundup(hot_required * 2 / p["nvmeTb"])
        if min_drives % 2 == 1:
            min_drives += 1
    cold_required = (cold / survivors) / p["fill"] if survivors >= 1 else float("nan")
    cold_lun = excel_roundup(cold_required / p["coldStep"]) * p["coldStep"] if math.isfinite(cold_required) else float("nan")
    nvme_drives = indexers * p["nvmeCount"]
    nvme_raw = nvme_drives * p["nvmeTb"]
    nvme_usable = indexers * raid_usable
    san = indexers * cold_lun if math.isfinite(cold_lun) else float("nan")
    steady_hot = hot_total / indexers if indexers else float("nan")
    steady_cold = cold / indexers if indexers else float("nan")
    fail_peers = indexers - p["failures"]
    fail_hot = hot_total / fail_peers if fail_peers > 0 else float("nan")
    fail_cold = cold / fail_peers if fail_peers > 0 else float("nan")
    servers = indexers + p["esCount"] + p["ahCount"] + p["cmCount"] + p["depCount"] + p["lmCount"] + p["dsCount"]
    cores = (
        indexers * p["idxCores"] + p["esCount"] * p["esCores"] + p["ahCount"] * p["ahCores"]
        + p["cmCount"] * p["cmCores"] + p["depCount"] * p["depCores"]
        + p["lmCount"] * p["lmCores"] + p["dsCount"] * p["dsCores"]
    )
    ram = (
        indexers * p["idxRam"] + p["esCount"] * p["esRam"] + p["ahCount"] * p["ahRam"]
        + p["cmCount"] * p["cmRam"] + p["depCount"] * p["depRam"]
        + p["lmCount"] * p["lmRam"] + p["dsCount"] * p["dsRam"]
    )
    es_ok = p["esCount"] == 1 if p["esMode"] == "single" else p["esCount"] >= 3 and p["esCount"] % 2 == 1
    ah_ok = p["ahCount"] == 1 if p["ahMode"] == "single" else p["ahCount"] >= 3 and p["ahCount"] % 2 == 1
    dep_ok = not (p["ahMode"] == "cluster" and p["ahCount"] >= 3 and p["depCount"] < 2)
    checks = [
        ("Search factor is within the replication factor", p["sf"] <= p["rf"], "Search factor cannot exceed replication factor."),
        ("Enough indexers to absorb the failure count", survivors >= 1 and indexers > p["failures"], "Add indexers or lower the failure count."),
        ("Failure case stays inside the design rate", math.isfinite(per_fail) and per_fail <= p["rate"] + 1e-9, "The failure case is above the design rate."),
        ("NVMe count is valid for RAID 10", p["nvmeCount"] >= 2 and p["nvmeCount"] % 2 == 0, "Use an even number of drives, at least 2."),
        ("Hot/warm drives cover the failure case", hot_fits, f"Use at least {min_drives} drives of this size, or a larger drive."),
        ("Enterprise Security search head count", es_ok, "Single instance is 1 search head. Clustered needs an odd number of at least 3."),
        ("Ad-hoc search head count", ah_ok, "Single instance is 1 search head. Clustered needs an odd number of at least 3."),
        ("Deployer per search head cluster", dep_ok, "Add a deployer for the ad-hoc cluster."),
    ]
    return Sizing(
        raw=p, base=base, indexers=indexers, per_up=per_up, per_one=per_one, per_fail=per_fail,
        gb_per_day=gb_per_day, hot_index=hot_index, dma=dma, hot_total=hot_total, cold=cold,
        online=hot_total + cold, frozen_data=frozen_data, frozen_provision=frozen_provision,
        frozen_one=frozen_one, frozen_all=frozen_all, full_frozen_one=full_one, full_frozen_all=full_all,
        sizing_peers=sizing_peers, survivors=survivors, hot_required=hot_required, raid_usable=raid_usable,
        hot_fits=hot_fits, min_drives=min_drives, cold_required=cold_required, cold_lun=cold_lun,
        nvme_drives=nvme_drives, nvme_raw=nvme_raw, nvme_usable=nvme_usable, san=san,
        steady_hot=steady_hot, steady_cold=steady_cold, fail_hot=fail_hot, fail_cold=fail_cold,
        servers=servers, cores=cores, ram=ram, checks=checks,
    )

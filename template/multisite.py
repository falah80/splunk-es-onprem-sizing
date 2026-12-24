"""Two-site sizing. The formulas match the multi-site calculator page."""

from __future__ import annotations

import math
from dataclasses import dataclass, field

from template.sizing import (
    INDEXER_CORES, INDEXER_TIER, downloaded_at, excel_roundup, site_name,
    _customer, _date, _fail, _flag, _number, _nvme, _version, _whole,
)

SCHEMA = "splunk-es-cmp-sizing/2"


def _copy_layout(origin, minimum, total):
    origin_copies = max(origin, minimum)
    extra = total - origin_copies - minimum
    if extra < -1e-9:
        return origin_copies, minimum, extra
    return origin_copies + max(0, extra), minimum, extra


@dataclass
class MultiSizing:
    raw: dict
    n1: int
    n2: int
    indexers: int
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


def normalize(payload):
    if not isinstance(payload, dict):
        _fail("The calculator file must be a JSON object.")
    required = (
        "ingest", "site1Share", "rate", "spares", "failures", "acceptAll",
        "hotDays", "coldDays", "frozenDays", "frozenCopies",
        "originRaw", "minRaw", "totalRaw", "originSearch", "minSearch", "totalSearch",
        "rawPct", "tsidxPct", "dmaFactor", "dmaDays", "dmaTimesSf", "frozenTsidx",
        "fillPct", "nvmeTb", "nvmeCount", "coldStep", "frozenStep",
        "iopsMin", "iopsTarget", "idxCores", "idxRam",
        "es1", "es2", "esCores", "esRam", "ah1", "ah2", "ahCores", "ahRam",
        "cmCount", "cmCores", "cmRam", "depCount", "depCores", "depRam",
        "lmCount", "lmCores", "lmRam", "dsCount", "dsCores", "dsRam",
    )
    optional = ("schema", "enterpriseVersion", "esVersion", "customer", "prepared", "site", "downloadedAt")
    unknown = sorted(set(payload) - set(required) - set(optional))
    if unknown:
        _fail("Unknown input: " + ", ".join(unknown) + ".")
    missing = [key for key in required if key not in payload]
    if missing:
        _fail("Missing input: " + ", ".join(missing) + ".")
    site = site_name(payload.get("site"))
    if site != "multi-site":
        _fail("This file is not from the multi-site calculator page.")
    data = {
        "schema": SCHEMA,
        "enterpriseVersion": _version(payload.get("enterpriseVersion"), "enterpriseVersion", "10.5"),
        "esVersion": _version(payload.get("esVersion"), "esVersion", "8.8"),
        "customer": _customer(payload.get("customer")),
        "prepared": _date(payload.get("prepared")),
        "site": site,
        "downloadedAt": downloaded_at(payload.get("downloadedAt")),
        "ingest": _number(payload["ingest"], "ingest", 0.01, 100000),
        "site1Share": _number(payload["site1Share"], "site1Share", 0, 100) / 100,
        "rate": _number(payload["rate"], "rate", 1, 1000),
        "spares": _whole(payload["spares"], "spares", 0, 100),
        "failures": _whole(payload["failures"], "failures", 0, 50),
        "acceptAll": _flag(payload["acceptAll"], "acceptAll"),
        "hotDays": _whole(payload["hotDays"], "hotDays", 0, 3650),
        "coldDays": _whole(payload["coldDays"], "coldDays", 0, 3650),
        "frozenDays": _whole(payload["frozenDays"], "frozenDays", 0, 3650),
        "frozenCopies": _whole(payload["frozenCopies"], "frozenCopies", 0, 5),
        "originRaw": _whole(payload["originRaw"], "originRaw", 1, 10),
        "minRaw": _whole(payload["minRaw"], "minRaw", 1, 10),
        "totalRaw": _whole(payload["totalRaw"], "totalRaw", 1, 20),
        "originSearch": _whole(payload["originSearch"], "originSearch", 1, 10),
        "minSearch": _whole(payload["minSearch"], "minSearch", 1, 10),
        "totalSearch": _whole(payload["totalSearch"], "totalSearch", 1, 20),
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
        "es1": _whole(payload["es1"], "es1", 0, 51),
        "es2": _whole(payload["es2"], "es2", 0, 51),
        "esCores": _whole(payload["esCores"], "esCores", 1, 256),
        "esRam": _whole(payload["esRam"], "esRam", 1, 4096),
        "ah1": _whole(payload["ah1"], "ah1", 0, 51),
        "ah2": _whole(payload["ah2"], "ah2", 0, 51),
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
    data["rawPct"] = data["raw"] * 100
    data["tsidxPct"] = data["tsidx"] * 100
    data["fillPct"] = data["fill"] * 100
    return data


def _site_count(accept_all, ingest, site_ingest, rate, spares):
    base_ingest = ingest if accept_all else max(site_ingest, 0)
    return excel_roundup(base_ingest / rate) + spares


def _round_step(value, step):
    if value is None or not math.isfinite(value) or step <= 0:
        return None
    return excel_roundup(value / step) * step


def calculate(payload):
    p = normalize(payload)
    site1 = p["ingest"] * p["site1Share"]
    site2 = p["ingest"] - site1
    raw_origin, raw_other, raw_extra = _copy_layout(p["originRaw"], p["minRaw"], p["totalRaw"])
    search_origin, search_other, search_extra = _copy_layout(p["originSearch"], p["minSearch"], p["totalSearch"])

    def born(ingest, raw_copies, search_copies):
        return ingest * (p["raw"] * raw_copies + p["tsidx"] * search_copies)

    gb1 = born(site1, raw_origin, search_origin) + born(site2, raw_other, search_other)
    gb2 = born(site2, raw_origin, search_origin) + born(site1, raw_other, search_other)
    dma = p["ingest"] * p["dmaFactor"] * (p["dmaDays"] / 365) / 1000
    if p["dmaTimesSf"]:
        dma *= p["totalSearch"]
    weight1 = site1 * search_origin + site2 * search_other
    weight2 = site2 * search_origin + site1 * search_other
    weight = weight1 + weight2
    dma1 = 0 if weight == 0 else dma * weight1 / weight
    dma2 = 0 if weight == 0 else dma * weight2 / weight
    hot1 = gb1 * p["hotDays"] / 1000 + dma1
    hot2 = gb2 * p["hotDays"] / 1000 + dma2
    cold1 = gb1 * p["coldDays"] / 1000
    cold2 = gb2 * p["coldDays"] / 1000
    n1 = _site_count(p["acceptAll"], p["ingest"], site1, p["rate"], p["spares"])
    n2 = _site_count(p["acceptAll"], p["ingest"], site2, p["rate"], p["spares"])
    surv1 = n1 - p["failures"]
    surv2 = n2 - p["failures"]
    per_down1 = p["ingest"] / n1 if n1 else float("nan")
    per_down2 = p["ingest"] / n2 if n2 else float("nan")
    raid = p["nvmeCount"] * p["nvmeTb"] / 2

    def required(amount, survivors):
        if survivors < 1 or p["fill"] <= 0:
            return float("nan")
        return (amount / survivors) / p["fill"]

    hot_req1 = required(hot1, surv1)
    hot_req2 = required(hot2, surv2)
    cold_req1 = required(cold1, surv1)
    cold_req2 = required(cold2, surv2)
    lun1 = _round_step(cold_req1, p["coldStep"])
    lun2 = _round_step(cold_req2, p["coldStep"])
    fraction = p["raw"] + p["tsidx"] if p["frozenTsidx"] else p["raw"]
    frozen_data = p["ingest"] * fraction * p["frozenDays"] / 1000
    frozen_one = _round_step(frozen_data / p["fill"], p["frozenStep"])
    frozen_all = None if frozen_one is None else frozen_one * p["frozenCopies"]
    clusters = (1 if p["es1"] >= 3 else 0) + (1 if p["es2"] >= 3 else 0)
    deployers = p["depCount"]
    indexers = n1 + n2
    servers = indexers + p["es1"] + p["es2"] + p["ah1"] + p["ah2"] + deployers + p["cmCount"] + p["lmCount"] + p["dsCount"]
    cores = (
        indexers * p["idxCores"] + (p["es1"] + p["es2"]) * p["esCores"] + (p["ah1"] + p["ah2"]) * p["ahCores"]
        + deployers * p["depCores"] + p["cmCount"] * p["cmCores"] + p["lmCount"] * p["lmCores"] + p["dsCount"] * p["dsCores"]
    )
    ram = (
        indexers * p["idxRam"] + (p["es1"] + p["es2"]) * p["esRam"] + (p["ah1"] + p["ah2"]) * p["ahRam"]
        + deployers * p["depRam"] + p["cmCount"] * p["cmRam"] + p["lmCount"] * p["lmRam"] + p["dsCount"] * p["dsRam"]
    )
    hot_fits1 = math.isfinite(hot_req1) and raid + 1e-6 >= hot_req1
    hot_fits2 = math.isfinite(hot_req2) and raid + 1e-6 >= hot_req2
    es1_ok = p["es1"] >= 3 and p["es1"] % 2 == 1
    es2_ok = p["es2"] == 0 or (p["es2"] >= 3 and p["es2"] % 2 == 1)
    checks = [
        ("A site loss stays inside the design rate", math.isfinite(per_down1) and math.isfinite(per_down2) and per_down1 <= p["rate"] + 1e-9 and per_down2 <= p["rate"] + 1e-9, "Add indexers or raise the design rate."),
        ("Raw copy minimums fit inside the total", raw_extra >= -1e-9, "Origin and per-site minimums exceed the total."),
        ("Searchable copy minimums fit inside the total", search_extra >= -1e-9, "Origin and per-site minimums exceed the total."),
        ("Searchable copies fit on the raw copies", search_origin <= raw_origin + 1e-9 and search_other <= raw_other + 1e-9, "A site is asked to search more copies than it stores."),
        ("Enough surviving peers to hold the origin copies", surv1 >= raw_origin and surv2 >= raw_origin, "A site cannot place that many copies after the failures."),
        ("NVMe count is valid for RAID 10", p["nvmeCount"] >= 2 and p["nvmeCount"] % 2 == 0, "Use an even number of drives, at least 2."),
        ("Drives cover both sites", hot_fits1 and hot_fits2, "Use more drives or a larger drive."),
        ("Enterprise Security at site 1", es1_ok, "Use an odd number of at least 3."),
        ("Enterprise Security at site 2", es2_ok, "Use 0, or an odd number of at least 3."),
        ("Deployer per search head cluster", deployers >= clusters, "Add a deployer for each Enterprise Security cluster."),
    ]
    result = MultiSizing(raw=p, n1=n1, n2=n2, indexers=indexers, servers=servers, cores=cores, ram=ram, checks=checks)
    result.site1_ingest = site1
    result.site2_ingest = site2
    result.raw_origin = raw_origin
    result.raw_other = raw_other
    result.search_origin = search_origin
    result.search_other = search_other
    result.gb1 = gb1
    result.gb2 = gb2
    result.hot1 = hot1
    result.hot2 = hot2
    result.cold1 = cold1
    result.cold2 = cold2
    result.dma = dma
    result.dma1 = dma1
    result.dma2 = dma2
    result.raid_usable = raid
    result.hot_req1 = hot_req1
    result.hot_req2 = hot_req2
    result.lun1 = lun1
    result.lun2 = lun2
    result.san1 = None if lun1 is None else n1 * lun1
    result.san2 = None if lun2 is None else n2 * lun2
    result.san = None if result.san1 is None or result.san2 is None else result.san1 + result.san2
    result.nvme_drives = indexers * p["nvmeCount"]
    result.nvme_raw = result.nvme_drives * p["nvmeTb"]
    result.nvme_usable = indexers * raid
    result.frozen_one = frozen_one
    result.frozen_all = frozen_all
    result.deployers = deployers
    result.per_down1 = per_down1
    result.per_down2 = per_down2
    result.per_normal1 = site1 / n1 if n1 else float("nan")
    result.per_normal2 = site2 / n2 if n2 else float("nan")
    result.surv1 = surv1
    result.surv2 = surv2
    result.hot_index1 = gb1 * p["hotDays"] / 1000
    result.hot_index2 = gb2 * p["hotDays"] / 1000
    result.frozen_data = frozen_data
    result.full_frozen_data = p["ingest"] * (p["raw"] + p["tsidx"]) * p["frozenDays"] / 1000
    result.full_frozen_one = _round_step(result.full_frozen_data / p["fill"], p["frozenStep"]) if p["fill"] else None
    result.cross_gb = p["ingest"] * (p["raw"] * raw_other + p["tsidx"] * search_other)
    return result

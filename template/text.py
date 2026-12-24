"""Display text for the CMP sizing template. Numbers follow the calculator."""

from __future__ import annotations

import math
from datetime import date, datetime

MONTHS = (
    "", "January", "February", "March", "April", "May", "June",
    "July", "August", "September", "October", "November", "December",
)
PRODUCT = "Splunk Enterprise and Splunk Enterprise Security Editions CMP"


def away(number, digits):
    if number is None or not math.isfinite(number):
        return None
    factor = 10 ** digits
    shifted = number * factor
    rounded = math.floor(shifted + 0.5) if shifted >= 0 else math.ceil(shifted - 0.5)
    return rounded / factor


def n(number, digits=0):
    value = away(number, digits)
    if value is None:
        return "—"
    if digits == 0:
        return f"{int(value):,}"
    return f"{value:,.{digits}f}"


def tb(number, digits=1):
    return n(number, digits) + " TB"


def gb(number):
    return n(number, 0) + " GB"


def long_date(value):
    current = value or date.today()
    return f"{current.day} {MONTHS[current.month]} {current.year}"


def long_datetime(value):
    current = value or datetime.now()
    return f"{current.day} {MONTHS[current.month]} {current.year}, {current.strftime('%H:%M')}"


def document_stamp(raw):
    return f"{raw['site']}  ·  {long_datetime(raw.get('generatedAt'))}"


def file_stamp(site, when):
    return f"{site}-{when.strftime('%Y-%m-%d-%H%M')}"


def tier_lower(sizing):
    return sizing.tier.lower()


def es_label(sizing):
    count = sizing.raw["esCount"]
    if sizing.raw["esMode"] == "single":
        return "1 Enterprise Security search head"
    return f"{count} Enterprise Security search heads"


def ah_label(sizing):
    count = sizing.raw["ahCount"]
    if sizing.raw["ahMode"] == "single":
        return "1 ad-hoc search head"
    return f"{count} ad-hoc search heads"


def es_runs(sizing):
    count = sizing.raw["esCount"]
    if sizing.raw["esMode"] == "single":
        return "Enterprise Security runs only on one search head."
    return f"Enterprise Security runs only on a {count}-node search head cluster."


def ah_runs(sizing):
    count = sizing.raw["ahCount"]
    if sizing.raw["ahMode"] == "single":
        return (
            "One additional standalone search head, with no premium app installed, "
            "carries ad-hoc search and any app that is not part of Enterprise Security."
        )
    return (
        f"A separate {count}-node search head cluster, with no premium app installed, "
        "carries ad-hoc search and any app that is not part of Enterprise Security."
    )


def management_count(sizing):
    p = sizing.raw
    return p["cmCount"] + p["depCount"] + p["lmCount"] + p["dsCount"]


def search_count(sizing):
    return sizing.raw["esCount"] + sizing.raw["ahCount"]


def frozen_phrase(sizing):
    copies = sizing.raw["frozenCopies"]
    kind = "raw journal and tsidx" if sizing.raw["frozenTsidx"] else "raw journal"
    one = tb(sizing.frozen_one, 0)
    if copies == 2:
        return f"{one} + {one} archive ({kind})"
    return f"{copies} × {one} archive ({kind})"


def disk_line(sizing):
    p = sizing.raw
    return (
        f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB NVMe, RAID 10 "
        f"({tb(sizing.raid_usable, 2)} usable). Cold LUN {tb(sizing.cold_lun, 0)}."
    )


def roles(sizing):
    p = sizing.raw
    es_disk = "200 GB SSD for the OS, plus 1 TB NVMe. Enterprise Security runs only here."
    ah_disk = "1 TB NVMe. Enterprise Security is not installed."
    return [
        ("Indexer", sizing.indexers, p["idxCores"], p["idxRam"],
         f"OS: 2× 480 GB SSD, RAID 1. Hot/warm: {disk_line(sizing)}"),
        ("Enterprise Security search head", p["esCount"], p["esCores"], p["esRam"], es_disk),
        ("Ad-hoc search head", p["ahCount"], p["ahCores"], p["ahRam"], ah_disk),
        ("Cluster manager", p["cmCount"], p["cmCores"], p["cmRam"], "500 GB SSD. One active, one standby."),
        ("Search head cluster deployer", p["depCount"], p["depCores"], p["depRam"], "500 GB SSD. One deployer for each search head cluster."),
        ("License manager and monitoring console", p["lmCount"], p["lmCores"], p["lmRam"], "1 TB SSD. One combined host."),
        ("Deployment server", p["dsCount"], p["dsCores"], p["dsRam"], "500 GB SSD."),
    ]

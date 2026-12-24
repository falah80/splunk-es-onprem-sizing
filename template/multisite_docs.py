"""Word and PowerPoint for inputs that come from the multi-site calculator page.

The section order and the slide order follow the two-site recommendation:
cover, recommendation, requirements, architecture, site loss, storage,
servers, search, management, network, assumptions, changes, and references.
"""

from __future__ import annotations

from docx import Document
from docx.shared import Cm, Pt as DocPt, RGBColor as DocRGB
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches

from template.docx_template import INK, MUTED, NAVY, TEAL, _bullet, _footer, _heading, _label, _para, _table
from template.pptx_template import (
    P_INK, P_MUTED, P_NAVY, P_TEAL, P_WHITE, SLIDE_H, SLIDE_W, add_rect, add_round, add_text, fill_table, kpi, new_slide,
)
from template.sizing import excel_roundup
from template.text import PRODUCT, document_stamp, gb, long_datetime, n, tb


def _cpu(cores):
    return f"{cores} cores ({cores * 2} vCPU)"


def _rate_result(value, rate):
    if value != value:
        return "Not enough peers"
    if value <= rate + 1e-9:
        return "Inside the rating"
    return "Above the rating"


def _factor(origin, minimum, total):
    return f"origin:{origin}, site1:{minimum}, site2:{minimum}, total:{total}"


def _balanced(sizing):
    lun1 = sizing.lun1 if sizing.lun1 is not None else float("nan")
    lun2 = sizing.lun2 if sizing.lun2 is not None else float("nan")
    return (
        sizing.n1 == sizing.n2
        and abs(sizing.site1_ingest - sizing.site2_ingest) < 0.5
        and abs(sizing.hot1 - sizing.hot2) < 0.05
        and abs(lun1 - lun2) < 0.05
    )


def _place(sizing):
    p = sizing.raw
    dep1 = 1 if p["es1"] >= 3 else 0
    dep2 = 1 if p["es2"] >= 3 else 0
    extra = sizing.deployers - dep1 - dep2
    if extra >= 0:
        dep1 += extra
    else:
        take = min(dep2, -extra)
        dep2 -= take
        dep1 = max(0, dep1 + extra + take)
    cm2 = 1 if p["cmCount"] >= 2 else 0
    cm1 = p["cmCount"] - cm2
    ds2 = 1 if p["dsCount"] >= 2 else 0
    ds1 = p["dsCount"] - ds2
    site1 = sizing.n1 + p["es1"] + p["ah1"] + dep1 + cm1 + p["lmCount"] + ds1
    site2 = sizing.n2 + p["es2"] + p["ah2"] + dep2 + cm2 + ds2
    return {
        "dep1": dep1, "dep2": dep2, "cm1": cm1, "cm2": cm2, "ds1": ds1, "ds2": ds2,
        "site1": site1, "site2": site2,
        "mgmt": dep1 + dep2 + p["cmCount"] + p["lmCount"] + p["dsCount"],
    }


def _failover_count(sizing):
    """Indexers per site that keep a site loss and the local failures inside the design rate."""
    p = sizing.raw
    if not p["acceptAll"] or p["rate"] <= 0:
        return None
    return excel_roundup(p["ingest"] / p["rate"]) + p["failures"]


def _combined(ingest, peers):
    return ingest / peers if peers > 0 else float("nan")


def _frozen_kind(p):
    return "raw journal and tsidx" if p["frozenTsidx"] else "raw journal"


def _es_where(p):
    cores = f"{_cpu(p['esCores'])}, {p['esRam']} GB"
    if p["es1"] >= 3 and p["es2"] == 0:
        return f"{p['es1']}-node search head cluster in site 1 only, {cores}. Linux only."
    return f"{p['es1']} in site 1 and {p['es2']} in site 2, {cores}. Each cluster stays in its own site."


def _ah_where(p):
    return (
        f"{p['ah1']} in site 1 and {p['ah2']} in site 2, "
        f"{_cpu(p['ahCores'])}, {p['ahRam']} GB. Enterprise Security is not installed."
    )


def build_multisite_docx(sizing, path):
    p = sizing.raw
    stamp = document_stamp(p)
    prepared = long_datetime(p.get("generatedAt"))
    placed = _place(sizing)
    doc = Document()
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    for attr, value in (
        ("left_margin", 1.8), ("right_margin", 1.8), ("top_margin", 1.8),
        ("bottom_margin", 1.8), ("header_distance", 0.6), ("footer_distance", 0.6),
    ):
        setattr(section, attr, Cm(value))
    section.different_first_page_header_footer = True
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = DocPt(11)
    normal.font.color.rgb = DocRGB.from_string(INK)
    _footer(section.footer.paragraphs[0], f"{PRODUCT}  ·  {p['site']}  ·  {prepared}  ·  ")
    section.first_page_footer.is_linked_to_previous = False
    section.first_page_footer.paragraphs[0].text = ""

    _para(doc, "ON-PREMISES SIZING TEMPLATE", size=11, bold=True, color=TEAL, before=36, after=8)
    _para(doc, "Splunk Enterprise", size=28, bold=True, color=NAVY, after=0)
    _para(doc, "and Splunk Enterprise Security", size=22, bold=True, color=NAVY, before=0, after=0)
    _para(doc, "Editions CMP", size=22, bold=True, color=NAVY, before=0, after=12)
    _para(
        doc,
        f"Enterprise {p['enterpriseVersion']}  ·  Enterprise Security {p['esVersion']}  ·  {gb(p['ingest'])} per day  ·  Linux",
        size=14, color=MUTED, after=2,
    )
    _para(doc, stamp, size=14, bold=True, color=NAVY, after=8)
    if p["customer"]:
        _para(doc, p["customer"], size=14, bold=True, color=NAVY, after=8)
    _para(doc, _design_line(sizing), size=12, after=16)
    _table(doc, ["", ""], [
        ["Servers", f"{sizing.servers}  ·  {placed['site1']} in site 1, {placed['site2']} in site 2"],
        ["Indexers", f"{sizing.indexers}  ·  {sizing.n1} in site 1, {sizing.n2} in site 2, {p['idxCores']} cores, {p['idxRam']} GB"],
        ["Search", _search_line(p)],
        ["Hot/warm", f"{tb(sizing.nvme_usable, 0)} usable NVMe, RAID 10, on the indexers"],
        ["Cold", f"{tb(sizing.san, 0)} usable SAN  ·  {tb(sizing.san1, 0)} in site 1, {tb(sizing.san2, 0)} in site 2"],
        ["Frozen", _frozen_cover(sizing)],
        ["Other site down", _down_cover(sizing)],
    ], [6.2, 11.2])
    status = "Inputs satisfy the two-site design rules." if sizing.ready else "Review the failed checks in section 1 before using these numbers."
    _para(
        doc,
        f"{stamp}. Planning estimate from published Splunk sizing ratios. {status} "
        "Enterprise Security at 1 TB/day, and any Enterprise Security disaster-recovery design, is a Professional Services review.",
        size=10, color=MUTED, before=14,
    )
    doc.add_page_break()

    _heading(doc, "1.  Recommendation")
    if not sizing.ready:
        _para(doc, "These inputs do not satisfy the two-site design rules. The numbers below still follow the formulas, and the failed checks are listed here.", before=0)
        _table(doc, ["Check", "Result"], [[name, "Pass" if ok else detail] for name, ok, detail in sizing.checks], [8.0, 9.4])
    for paragraph in _recommendation(sizing, placed):
        _para(doc, paragraph)

    _heading(doc, "2.  Requirements")
    _table(doc, ["Input", "Value"], _requirement_rows(sizing), [5.2, 12.2])
    _para(
        doc,
        f"Enterprise Security 8.x is documented as compatible with Splunk Enterprise 9.2 and later, which covers {p['enterpriseVersion']}. Every Splunk server needs a CPU with AVX, SSE4.2, and AES-NI.",
        before=8,
    )

    _heading(doc, "3.  Architecture")
    _para(doc, (
        "This is the Splunk Validated Architecture multisite pattern with an indexer cluster and a search head cluster in one site "
        "(category M13 for the Enterprise Security site). Search heads use site affinity and prefer the indexers in their own site. "
        "Forwarders prefer the indexers in their own site and fail over to the other site."
    ))
    _table(doc, ["Tier", "What it does", "Where it runs"], _architecture_rows(sizing), [3.6, 6.6, 7.2])

    _heading(doc, "4.  Indexers and site loss")
    _para(doc, _indexer_intro(sizing))
    if sizing.n1 == sizing.n2:
        _table(
            doc,
            ["Indexers still up in the site", _local_header(sizing), _down_header(sizing)],
            _peer_rows(sizing, sizing.n1, sizing.site1_ingest),
            [5.6, 6.2, 5.6],
        )
    else:
        _label(doc, "Site 1")
        _table(doc, ["Indexers still up", "Ingest that originates here", "Other site down"], _peer_rows(sizing, sizing.n1, sizing.site1_ingest), [5.6, 6.2, 5.6])
        _label(doc, "Site 2")
        _table(doc, ["Indexers still up", "Ingest that originates here", "Other site down"], _peer_rows(sizing, sizing.n2, sizing.site2_ingest), [5.6, 6.2, 5.6])
    _para(doc, _combined_para(sizing), before=8)
    _para(doc, _ceiling_para(sizing))
    _para(doc, _class_para(sizing))

    _heading(doc, "5.  Storage calculation")
    _para(doc, (
        f"The cluster-wide formula does not change. Splunk’s planning ratio is about {n(p['rawPct'], 0)} percent of the original size "
        f"for the compressed raw journal and about {n(p['tsidxPct'], 0)} percent for the tsidx files. "
        f"Raw copies follow the total replication count of {p['totalRaw']}. Tsidx copies follow the total searchable count of {p['totalSearch']}."
    ))
    _label(doc, "Cluster footprint per retained day")
    both = sizing.gb1 + sizing.gb2
    _para(doc, (
        f"{n(p['ingest'], 0)} GB × ({n(p['rawPct'], 0)}% × {sizing.raw_origin + sizing.raw_other} + "
        f"{n(p['tsidxPct'], 0)}% × {sizing.search_origin + sizing.search_other}) = {n(both, 0)} GB per day, across both sites."
    ))
    _para(doc, _share_para(sizing))
    _para(doc, _dma_para(sizing))
    _storage_table(doc, sizing)
    _para(doc, _ratio_note(sizing), before=8)

    _heading(doc, "5.1  Why each indexer disk is larger than an even share", 2)
    _para(doc, _disk_reason(sizing, 1))
    if not _balanced(sizing):
        _para(doc, _disk_reason(sizing, 2))
    _para(doc, (
        "A site loss does not pile the missing site’s copies back onto the survivor. Each site already holds the copies the site factors require, "
        "and the cluster waits for the missing site instead of recreating every missing copy on one site. The disk above is for an in-site indexer failure."
    ))

    _heading(doc, "6.  Storage to buy")
    _table(doc, ["Pool", "Layout", "Capacity to purchase"], _buy_rows(sizing), [4.6, 7.2, 5.6])
    for title, bullets in _storage_notes(sizing):
        _label(doc, title)
        for bullet in bullets:
            _bullet(doc, bullet)

    _heading(doc, "7.  Server bill of materials")
    _para(doc, _server_intro(sizing, placed))
    _table(doc, ["Role", "Site 1", "Site 2", "CPU and RAM", "Disk"], _bom_rows(sizing, placed), [4.0, 1.7, 1.9, 4.2, 5.6])
    _label(doc, "Compute")
    _table(doc, ["Group", "Cores", "RAM"], _compute_rows(sizing, placed), [9.0, 4.2, 4.2])

    _heading(doc, "8.  Search tier")
    for paragraph in _search_paragraphs(sizing):
        _para(doc, paragraph)

    _heading(doc, "9.  Management tier")
    for bullet in _management_bullets(sizing, placed):
        _bullet(doc, bullet)

    _heading(doc, "10.  Network")
    for bullet in _network_bullets(sizing):
        _bullet(doc, bullet)

    _heading(doc, "11.  Assumptions")
    for bullet in _assumption_bullets(sizing):
        _bullet(doc, bullet)

    _heading(doc, "12.  What would change this design")
    _table(doc, ["Condition", "What to change"], _change_rows(sizing), [6.4, 11.0])

    _heading(doc, "13.  References")
    for bullet in _references(sizing):
        _bullet(doc, bullet)
    _para(
        doc,
        "This document is a planning estimate produced from the online calculator inputs. It is not a Splunk Professional Services sizing. "
        "Confirm the multisite factors, the Enterprise Security placement, and the measured compression ratio before the hardware order.",
        size=10, color=MUTED, before=8,
    )
    _para(doc, stamp, size=11, bold=True, color=NAVY, before=8)

    core = doc.core_properties
    core.title = PRODUCT
    core.subject = f"On-premises CMP sizing template for {gb(p['ingest'])} per day, {stamp}"
    core.category = "Sizing template"
    core.comments = f"Generated from the multi-site calculator. {stamp}. Splunk SOAR is not included."
    doc.save(path)


def _design_line(sizing):
    p = sizing.raw
    if p["es2"] == 0:
        es = f"Enterprise Security search heads kept in site 1 ({p['es1']})"
    else:
        es = f"Enterprise Security search heads in site 1 ({p['es1']}) and site 2 ({p['es2']})"
    return (
        f"Design from the calculator: one multisite indexer cluster, {sizing.n1} {sizing.tier.lower()} indexers in site 1 "
        f"and {sizing.n2} in site 2, {es}, an ad-hoc search head count of {p['ah1']} and {p['ah2']}, "
        "and a cold SAN in each site."
    )


def _search_line(p):
    return f"Site 1: {p['es1']} Enterprise Security + {p['ah1']} ad-hoc. Site 2: {p['es2']} Enterprise Security + {p['ah2']} ad-hoc."


def _frozen_cover(sizing):
    p = sizing.raw
    if p["frozenCopies"] == 2:
        return f"{tb(sizing.frozen_one, 0)} in one site, replicated to {tb(sizing.frozen_one, 0)} in the other"
    return f"{p['frozenCopies']} × {tb(sizing.frozen_one, 0)}"


def _down_cover(sizing):
    p = sizing.raw
    if not p["acceptAll"]:
        return "Each site is sized for the ingest that originates there"
    if sizing.n1 == sizing.n2:
        return f"{n(sizing.per_down1, 0)} GB/day on each of the {sizing.n1} remaining indexers"
    return f"Site 1 {n(sizing.per_down1, 0)} GB/day on {sizing.n1} peers. Site 2 {n(sizing.per_down2, 0)} GB/day on {sizing.n2} peers."


def _recommendation(sizing, placed):
    p = sizing.raw
    kind = _frozen_kind(p)
    paragraphs = [
        (
            f"Buy {sizing.servers} Linux servers across two sites and give each site its own cold array. "
            f"{sizing.indexers} indexers, {sizing.n1} in site 1 and {sizing.n2} in site 2, run the Splunk {sizing.tier.lower()} specification "
            f"of {p['idxCores']} physical cores and {p['idxRam']} GB of RAM. "
            f"Each indexer keeps {p['hotDays']} days of hot and warm data on local NVMe in hardware RAID 10 "
            f"and mounts a SAN LUN for {p['coldDays']} days of cold data "
            f"({tb(sizing.lun1, 0)} in site 1, {tb(sizing.lun2, 0)} in site 2). "
            f"Frozen data, a further {p['frozenDays']} days of the {kind}, is {tb(sizing.frozen_all, 0)} across {p['frozenCopies']} copies, off the indexers."
        ),
        (
            f"The indexers are one multisite cluster. The originating site holds {sizing.raw_origin} raw copies and {sizing.search_origin} searchable copies. "
            f"The other site holds {sizing.raw_other} raw copies and {sizing.search_other} searchable copies. "
            f"The site factors are {_factor(p['originRaw'], p['minRaw'], p['totalRaw'])} for replication and "
            f"{_factor(p['originSearch'], p['minSearch'], p['totalSearch'])} for search."
        ),
        _es_recommendation(sizing, placed),
        _ingest_recommendation(sizing),
    ]
    return paragraphs


def _es_recommendation(sizing, placed):
    p = sizing.raw
    standby = ""
    if p["es2"] == 0:
        standby = (
            f" Bringing Enterprise Security up after site 1 is lost is a warm standby of three more search heads and a second deployer, "
            f"not a second active cluster. That standby is not in the {sizing.servers} servers."
        )
    elif p["es2"] >= 3:
        standby = " Treat the site 2 search heads as a warm standby. Two active Enterprise Security clusters would produce two sets of notables."
    return (
        f"Enterprise Security runs on {p['es1']} search heads in site 1 and {p['es2']} in site 2. It is not stretched across the sites. "
        f"Ad-hoc search is {p['ah1']} search heads in site 1 and {p['ah2']} in site 2, with no premium app installed."
        + standby
    )


def _ingest_recommendation(sizing):
    p = sizing.raw
    spare = (
        f" {p['spares']} spare indexers are included in each site on top of the failover count."
        if p["spares"] else ""
    )
    if p["acceptAll"] and sizing.n1 == sizing.n2:
        return (
            f"{sizing.n1} indexers in a site are the number that can take the full {gb(p['ingest'])} per day at the {n(p['rate'], 0)} GB/day rating "
            f"when the other site is gone. That case is {n(sizing.per_down1, 0)} GB/day on each remaining indexer. "
            f"In normal operation site 1 originates {n(sizing.site1_ingest, 0)} GB/day, about {n(sizing.per_normal1, 0)} GB/day on each indexer, "
            f"and site 2 originates {n(sizing.site2_ingest, 0)} GB/day, about {n(sizing.per_normal2, 0)} GB/day."
            + spare
        )
    if p["acceptAll"]:
        return (
            f"Each site is sized to accept the full {gb(p['ingest'])} per day. Site 1 then runs at {n(sizing.per_down1, 0)} GB/day "
            f"and site 2 at {n(sizing.per_down2, 0)} GB/day."
            + spare
        )
    return (
        f"Each site is sized only for the ingest that originates there: {n(sizing.site1_ingest, 0)} GB/day at site 1 "
        f"and {n(sizing.site2_ingest, 0)} GB/day at site 2. A site loss is not inside this buy."
        + spare
    )


def _requirement_rows(sizing):
    p = sizing.raw
    kind = _frozen_kind(p)
    es = "One search head cluster, contained in site 1" if p["es2"] == 0 else f"{p['es1']} search heads in site 1 and {p['es2']} in site 2, each cluster in its own site"
    rate = (
        f"{n(p['rate'], 0)} GB/day, applied to a site that has to take the full {gb(p['ingest'])}"
        if p["acceptAll"] else f"{n(p['rate'], 0)} GB/day, applied to the ingest that originates in that site"
    )
    return [
        ["Platform", f"Splunk Enterprise {p['enterpriseVersion']}, Enterprise Security {p['esVersion']}, Editions CMP, on premises"],
        ["Operating system", "64-bit Linux. Enterprise Security search head clusters are supported on Linux only."],
        ["Daily ingest", f"{gb(p['ingest'])} across both sites, {n(sizing.site1_ingest, 0)} GB originating in site 1 and {n(sizing.site2_ingest, 0)} GB in site 2"],
        ["Indexer design rate", rate],
        ["Sites", "Two. One multisite indexer cluster."],
        ["Hot/warm retention", f"{p['hotDays']} days, local SSD, hardware RAID 10"],
        ["Cold retention", f"{p['coldDays']} days, SAN LUN on each indexer, array local to the site"],
        ["Searchable online", f"{p['hotDays'] + p['coldDays']} days ({p['hotDays']} + {p['coldDays']})"],
        ["Frozen archive", f"{p['frozenDays']} days after cold, {kind}, {p['frozenCopies']} copies"],
        ["Site replication factor", _factor(p["originRaw"], p["minRaw"], p["totalRaw"])],
        ["Site search factor", _factor(p["originSearch"], p["minSearch"], p["totalSearch"])],
        ["Enterprise Security", es],
    ]


def _architecture_rows(sizing):
    p = sizing.raw
    kind = _frozen_kind(p)
    cold = f"{tb(sizing.lun1, 0)} block LUN per indexer in site 1 ({tb(sizing.san1, 0)} SAN) and {tb(sizing.lun2, 0)} in site 2 ({tb(sizing.san2, 0)} SAN)."
    if _balanced(sizing):
        cold = f"{tb(sizing.lun1, 0)} block LUN per indexer. {tb(sizing.san1, 0)} SAN in each site."
    return [
        ["Collection", "Universal forwarders send to the local site, then fail over.", "Not sized here. No intermediate forwarder tier."],
        ["Indexing", "Parse, index, replicate across sites, and search.", f"{sizing.indexers} indexers, {sizing.n1} in site 1 and {sizing.n2} in site 2, one multisite cluster."],
        ["Hot/warm", f"Newest {p['hotDays']} days, including data-model summaries.", "Local NVMe, RAID 10, on each indexer."],
        ["Cold", f"Next {p['coldDays']} days. Still searchable.", cold],
        ["Frozen", f"{p['frozenDays']} days of {kind} after data leaves cold.", _frozen_cover(sizing) + "."],
        ["Enterprise Security search", "Detections, notables, dashboards.", _es_where(p)],
        ["Ad-hoc search", "Interactive search and non-security apps.", _ah_where(p)],
        ["Management", "Cluster coordination, apps, license, monitoring, forwarders.", "Split so a site loss does not remove the only manager or the only deployment server."],
    ]


def _local_header(sizing):
    return f"Other site up, {n(sizing.site1_ingest, 0)} GB local"


def _down_header(sizing):
    return f"Other site down, {n(sizing.raw['ingest'], 0)} GB on this site"


def _peer_rows(sizing, count, local):
    p = sizing.raw
    rows = []
    seen = set()
    for peers in (count, count - 1, count - p["failures"]):
        if peers < 1 or peers in seen or peers > count:
            continue
        seen.add(peers)
        rows.append([
            str(peers),
            f"{n(local / peers, 0)} GB/day",
            f"{n(p['ingest'] / peers, 0)} GB/day",
        ])
    return rows or [["—", "—", "—"]]


def _indexer_intro(sizing):
    p = sizing.raw
    if p["acceptAll"] and sizing.n1 == sizing.n2:
        return (
            f"The binding case is the loss of a whole site, not the loss of {p['failures']} indexers inside a healthy pair of sites. "
            f"{sizing.n1} indexers can carry {gb(p['ingest'])} per day at {n(sizing.per_down1, 0)} GB/day each, "
            f"which is {_rate_result(sizing.per_down1, p['rate']).lower()}. That is why each site has {sizing.n1}, {sizing.indexers} in total."
        )
    return (
        f"Site 1 has {sizing.n1} indexers and site 2 has {sizing.n2}. "
        f"With the other site down, site 1 runs at {n(sizing.per_down1, 0)} GB/day and site 2 at {n(sizing.per_down2, 0)} GB/day."
    )


def _combined_para(sizing):
    p = sizing.raw
    if not p["acceptAll"] or sizing.n1 != sizing.n2:
        return (
            f"Disk in each site is sized for {p['failures']} indexer failures inside that site, with the volumes still near {n(p['fillPct'], 0)} percent full. "
            "A site loss is a separate case from those in-site failures."
        )
    left = sizing.n1 - p["failures"]
    local = _combined(sizing.site1_ingest, left)
    full = _combined(p["ingest"], left)
    needed = _failover_count(sizing)
    if full <= p["rate"] + 1e-9:
        extra = "That combined case stays inside the rating."
    else:
        extra = (
            f"That combined case is outside the rating. Keeping a site loss and {p['failures']} indexer failures inside the rating "
            f"takes {needed} indexers in each site."
        )
    return (
        f"While both sites are up, losing {p['failures']} indexers in one site leaves that site at {n(local, 0)} GB/day. "
        f"Losing the other site and then {p['failures']} more indexers moves the survivors to {n(full, 0)} GB/day. {extra}"
    )


def _ceiling_para(sizing):
    p = sizing.raw
    return (
        f"{n(p['rate'], 0)} gigabytes per day is a design ceiling, not a product limit. "
        "Enterprise Security’s published mid-range test is about 100 GB/day per indexer. "
        "The Enterprise Security reference band of 100–150 GB/day was measured on 16 cores and 32 GB. "
        "A much larger test reached about 188 GB/day per indexer and already showed a 4.9 percent skipped-search rate. "
        f"Plan a site loss to {n(p['rate'], 0)}. Do not plan production at the 188 GB/day point."
    )


def _class_para(sizing):
    p = sizing.raw
    return (
        f"The {sizing.tier.lower()} indexer is the selected class: {p['idxCores']} physical cores "
        f"({sizing.vcpu} vCPU at 2 GHz or faster) and {p['idxRam']} GB of RAM. "
        "The Enterprise Security minimum is 16 cores and 32 GB. The high-performance indexer, 48 cores and 128 GB, "
        "is the step up if enabled detections move well past the roughly 60 in the mid-range test, or if data-model acceleration falls behind. "
        f"If the indexers are virtual machines, reserve the {p['idxCores']} cores and {p['idxRam']} GB. "
        "A virtual indexer ingests about 10 to 15 percent more slowly than the same specification on bare metal."
    )


def _share_para(sizing):
    p = sizing.raw
    return (
        f"Site 1 stores {n(sizing.gb1, 0)} GB per retained day and site 2 stores {n(sizing.gb2, 0)} GB. "
        f"The originating site holds {sizing.raw_origin} raw copies and {sizing.search_origin} searchable copies of its own data, "
        f"and the other site holds {sizing.raw_other} raw copies and {sizing.search_other} searchable copies of that data. "
        f"With {n(p['site1Share'] * 100, 0)} percent of ingest entering at site 1, that split is {n(sizing.site1_ingest, 0)} GB/day and {n(sizing.site2_ingest, 0)} GB/day."
    )


def _dma_para(sizing):
    p = sizing.raw
    base = p["ingest"] * p["dmaFactor"] * (p["dmaDays"] / 365) / 1000
    if p["dmaTimesSf"]:
        return (
            f"Enterprise Security data-model summaries add daily gigabytes × {n(p['dmaFactor'], 1)} scaled to {p['dmaDays']} days, "
            f"then times the {p['totalSearch']} searchable copies. That is {tb(sizing.dma, 1)} for the cluster "
            f"({tb(base, 1)} before the search factor), with {tb(sizing.dma1, 1)} on the fast disk in site 1 and {tb(sizing.dma2, 1)} in site 2."
        )
    return (
        f"Enterprise Security data-model summaries add {tb(sizing.dma, 1)} on the indexer tier. "
        f"The calculator is not multiplying summaries by the searchable-copy count. Site 1 holds {tb(sizing.dma1, 1)} and site 2 holds {tb(sizing.dma2, 1)}."
    )


def _storage_table(doc, sizing):
    p = sizing.raw
    online1 = sizing.hot1 + sizing.cold1
    online2 = sizing.hot2 + sizing.cold2
    if _balanced(sizing):
        _table(doc, ["Tier", "Days", "Per site", "Both sites"], [
            ["Hot/warm index data", str(p["hotDays"]), tb(sizing.hot_index1, 2), tb(sizing.hot_index1 + sizing.hot_index2, 1)],
            ["Data-model summaries", f"up to {p['dmaDays']} days", tb(sizing.dma1, 1), tb(sizing.dma, 1)],
            ["Hot/warm total", str(p["hotDays"]), tb(sizing.hot1, 2), tb(sizing.hot1 + sizing.hot2, 1)],
            ["Cold", str(p["coldDays"]), tb(sizing.cold1, 1), tb(sizing.cold1 + sizing.cold2, 1)],
            ["Searchable online", str(p["hotDays"] + p["coldDays"]), tb(online1, 1), tb(online1 + online2, 1)],
            ["Frozen, one copy", str(p["frozenDays"]), f"{tb(sizing.frozen_one, 0)} to buy", _frozen_cover(sizing)],
        ], [4.8, 2.8, 4.6, 5.2])
        return
    _table(doc, ["Tier", "Days", "Site 1", "Site 2", "Both"], [
        ["Hot/warm index data", str(p["hotDays"]), tb(sizing.hot_index1, 2), tb(sizing.hot_index2, 2), tb(sizing.hot_index1 + sizing.hot_index2, 1)],
        ["Data-model summaries", f"up to {p['dmaDays']} days", tb(sizing.dma1, 1), tb(sizing.dma2, 1), tb(sizing.dma, 1)],
        ["Hot/warm total", str(p["hotDays"]), tb(sizing.hot1, 2), tb(sizing.hot2, 2), tb(sizing.hot1 + sizing.hot2, 1)],
        ["Cold", str(p["coldDays"]), tb(sizing.cold1, 1), tb(sizing.cold2, 1), tb(sizing.cold1 + sizing.cold2, 1)],
        ["Searchable online", str(p["hotDays"] + p["coldDays"]), tb(online1, 1), tb(online2, 1), tb(online1 + online2, 1)],
    ], [3.6, 2.4, 3.6, 3.6, 4.2])


def _ratio_note(sizing):
    p = sizing.raw
    provision = sizing.frozen_data / p["fill"] if p["fill"] else float("nan")
    return (
        f"The frozen line is the buy, not the raw size. One copy is {tb(sizing.frozen_data, 1)} of data. "
        f"At a {n(p['fillPct'], 0)} percent fill limit that is {tb(provision, 1)}, rounded to {tb(sizing.frozen_one, 0)}. "
        f"The {n(p['rawPct'], 0)} percent and {n(p['tsidxPct'], 0)} percent figures are Splunk’s syslog-style ballpark. "
        "If a 30-day sample shows one searchable copy at about 70 percent of the original size instead of 50 percent, multiply the hot/warm and cold figures by about 1.4."
    )


def _disk_reason(sizing, site):
    p = sizing.raw
    peers = sizing.n1 if site == 1 else sizing.n2
    survivors = sizing.surv1 if site == 1 else sizing.surv2
    hot = sizing.hot1 if site == 1 else sizing.hot2
    cold = sizing.cold1 if site == 1 else sizing.cold2
    required = sizing.hot_req1 if site == 1 else sizing.hot_req2
    lun = sizing.lun1 if site == 1 else sizing.lun2
    label = "Each site" if _balanced(sizing) else f"Site {site}"
    if peers < 1 or survivors < 1:
        return f"{label} does not have enough surviving indexers to place the copies after {p['failures']} failures."
    return (
        f"{label} holds {tb(hot, 2)} of hot/warm data. An even split across {peers} indexers is about {tb(hot / peers, 1)} each, "
        f"and an even split of {tb(cold, 1)} of cold is about {tb(cold / peers, 1)} each. "
        f"When {p['failures']} indexers in that site are down, the copies that must remain in the site are rebuilt onto the other {survivors}. "
        f"Each survivor then holds about {tb(hot / survivors, 1)} of hot/warm and about {tb(cold / survivors, 1)} of cold. "
        f"At a {n(p['fillPct'], 0)} percent fill limit the indexer needs {tb(required, 1)} of usable NVMe and a {tb(lun, 0)} cold LUN."
    )


def _buy_rows(sizing):
    p = sizing.raw
    nvme = f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB enterprise NVMe, hardware RAID 10"
    usable = f"{tb(sizing.raid_usable, 1)} usable per indexer"
    if _balanced(sizing):
        drives = sizing.n1 * p["nvmeCount"]
        return [
            ["Hot/warm, each indexer", nvme, usable],
            ["Hot/warm, one site", f"{sizing.n1} indexers × {p['nvmeCount']} drives", f"{drives} drives, {tb(drives * p['nvmeTb'], 0)} raw, {tb(sizing.n1 * sizing.raid_usable, 1)} usable"],
            ["Hot/warm, both sites", f"{sizing.indexers} indexers × {p['nvmeCount']} drives", f"{sizing.nvme_drives} drives, {tb(sizing.nvme_raw, 0)} raw, {tb(sizing.nvme_usable, 0)} usable"],
            ["Cold, each indexer", "One block LUN, Fibre Channel or iSCSI", f"{tb(sizing.lun1, 0)} usable"],
            ["Cold, one site", f"{sizing.n1} LUNs on a SAN in that site", f"{tb(sizing.san1, 0)} usable"],
            ["Cold, both sites", "Two arrays, one per site", f"{tb(sizing.san, 0)} usable"],
            ["Frozen", _frozen_cover(sizing), tb(sizing.frozen_all, 0)],
            ["Indexer operating system", "2× 480 GB SSD, RAID 1, per indexer", "Separate from index data"],
        ]
    return [
        ["Hot/warm, each indexer", nvme, usable],
        ["Hot/warm, site 1", f"{sizing.n1} indexers × {p['nvmeCount']} drives", f"{tb(sizing.n1 * sizing.raid_usable, 1)} usable"],
        ["Hot/warm, site 2", f"{sizing.n2} indexers × {p['nvmeCount']} drives", f"{tb(sizing.n2 * sizing.raid_usable, 1)} usable"],
        ["Cold, site 1", f"{sizing.n1} LUNs", f"{tb(sizing.lun1, 0)} each, {tb(sizing.san1, 0)} usable"],
        ["Cold, site 2", f"{sizing.n2} LUNs", f"{tb(sizing.lun2, 0)} each, {tb(sizing.san2, 0)} usable"],
        ["Frozen", _frozen_cover(sizing), tb(sizing.frozen_all, 0)],
        ["Indexer operating system", "2× 480 GB SSD, RAID 1, per indexer", "Separate from index data"],
    ]


def _storage_notes(sizing):
    p = sizing.raw
    kind = _frozen_kind(p)
    iops_site = sizing.n1 if _balanced(sizing) else None
    if iops_site:
        iops = (
            f"Each LUN must sustain at least {n(p['iopsMin'], 0)} IOPS while all {iops_site} indexers in the site are active. "
            f"That is {n(iops_site * p['iopsMin'], 0)} IOPS per array. Size for {n(p['iopsTarget'], 0)} IOPS per LUN, "
            f"{n(iops_site * p['iopsTarget'], 0)} IOPS per array, if investigators routinely search past {p['hotDays']} days."
        )
    else:
        iops = (
            f"Each LUN must sustain at least {n(p['iopsMin'], 0)} IOPS. "
            f"Site 1 is {n(sizing.n1 * p['iopsMin'], 0)} IOPS minimum and {n(sizing.n1 * p['iopsTarget'], 0)} IOPS if cold search is routine. "
            f"Site 2 is {n(sizing.n2 * p['iopsMin'], 0)} and {n(sizing.n2 * p['iopsTarget'], 0)}."
        )
    alt = ""
    if p["nvmeCount"] == 4 and abs(p["nvmeTb"] - 7.68) < 0.01:
        alt = "Four 7.68 TB drives in RAID 10 are the selected layout. If those drives are not available, two 15.36 TB drives in RAID 1 give the same usable space."
    elif p["nvmeCount"] == 4 and abs(p["nvmeTb"] - 15.36) < 0.01:
        alt = "If 15.36 TB NVMe drives are not available, 8× 7.68 TB NVMe in RAID 10 is the same usable space."
    hot = [
        "Hardware RAID 10. A single drive failure must not take the indexer out of the cluster. Replication across sites still protects the bucket if the whole peer dies.",
        f"{tb(sizing.raid_usable, 1)} usable covers the failure requirement of {tb(sizing.hot_req1, 1)} in site 1 and {tb(sizing.hot_req2, 1)} in site 2.",
    ]
    if alt:
        hot.append(alt)
    hot.append("Keep hot and warm buckets on local disk. Do not place them on NFS. Data-model summaries use this same volume.")
    hot.append("The operating system and $SPLUNK_HOME stay on the RAID 1 SSD pair. The install volume needs at least 800 sustained IOPS. Indexing stops when a volume drops below 5 GB free.")
    frozen = [
        "Archive once, then replicate that archive to the other site when two copies are kept. Do not let both sites archive their own copy of the same bucket, or the archive doubles.",
        "The replication factor does not apply to the archive. The indexer deletes its bucket after the archive copy is written.",
    ]
    if p["frozenTsidx"]:
        frozen.append(f"This design archives the whole bucket, {kind}. That is {tb(sizing.frozen_one, 0)} per copy.")
    else:
        frozen.append(
            f"Archiving the whole bucket, raw data plus tsidx, so a thaw skips a rebuild, is {tb(sizing.full_frozen_one, 0)} per copy instead of {tb(sizing.frozen_one, 0)}."
        )
    return [
        ("Hot/warm", hot),
        ("Cold", [
            "Each site has its own SAN. A LUN in the failed site cannot serve the survivor.",
            "Present each LUN as block storage, Fibre Channel or iSCSI, and format it on the indexer. NFS is supported for cold and is slower to search.",
            iops,
        ]),
        ("Frozen", frozen),
    ]


def _server_intro(sizing, placed):
    p = sizing.raw
    return (
        f"{sizing.servers} Linux servers. Site 1 has {placed['site1']} and site 2 has {placed['site2']}. "
        f"Cluster managers are {p['cmCount']}, with the second host in site 2 when two are deployed. "
        f"License and monitoring stay in site 1 ({p['lmCount']}). Deployment servers are {p['dsCount']}, split one to each site when two are deployed. "
        "Indexer hardware is the same class in both sites."
    )


def _cm_labels(placed):
    if placed["cm1"] == 1 and placed["cm2"] == 1:
        return "1 active", "1 standby"
    return str(placed["cm1"]), str(placed["cm2"])


def _bom_rows(sizing, placed):
    p = sizing.raw
    cm1, cm2 = _cm_labels(placed)
    disk = (
        f"OS: 2× 480 GB SSD, RAID 1. Hot/warm: {p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB NVMe, RAID 10. "
        f"Cold: {tb(sizing.lun1, 0)} SAN LUN."
    )
    if not _balanced(sizing):
        disk = (
            f"OS: 2× 480 GB SSD, RAID 1. Hot/warm: {p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB NVMe, RAID 10. "
            f"Cold LUN {tb(sizing.lun1, 0)} in site 1 and {tb(sizing.lun2, 0)} in site 2."
        )
    return [
        ["Indexer", str(sizing.n1), str(sizing.n2), f"{_cpu(p['idxCores'])}, {p['idxRam']} GB", disk],
        ["Enterprise Security search head", str(p["es1"]), str(p["es2"]), f"{_cpu(p['esCores'])}, {p['esRam']} GB", "OS 200 GB SSD, plus 1 TB NVMe."],
        ["Ad-hoc search head", str(p["ah1"]), str(p["ah2"]), f"{_cpu(p['ahCores'])}, {p['ahRam']} GB", "1 TB NVMe. Enterprise Security is not installed."],
        ["Cluster manager", cm1, cm2, f"{p['cmCores']} cores, {p['cmRam']} GB", "500 GB SSD."],
        ["Search head cluster deployer", str(placed["dep1"]), str(placed["dep2"]), f"{p['depCores']} cores, {p['depRam']} GB", "500 GB SSD. One deployer for each Enterprise Security cluster."],
        ["License manager and monitoring console", str(p["lmCount"]), "0", f"{p['lmCores']} cores, {p['lmRam']} GB", "1 TB SSD. One combined host in site 1."],
        ["Deployment server", str(placed["ds1"]), str(placed["ds2"]), f"{p['dsCores']} cores, {p['dsRam']} GB", "500 GB SSD."],
        ["Total servers", str(placed["site1"]), str(placed["site2"]), f"{sizing.servers} servers", ""],
    ]


def _compute_rows(sizing, placed):
    p = sizing.raw
    es = p["es1"] + p["es2"]
    ah = p["ah1"] + p["ah2"]
    mgmt_cores = sizing.deployers * p["depCores"] + p["cmCount"] * p["cmCores"] + p["lmCount"] * p["lmCores"] + p["dsCount"] * p["dsCores"]
    mgmt_ram = sizing.deployers * p["depRam"] + p["cmCount"] * p["cmRam"] + p["lmCount"] * p["lmRam"] + p["dsCount"] * p["dsRam"]
    return [
        [f"{sizing.indexers} indexers", n(sizing.indexers * p["idxCores"], 0), f"{n(sizing.indexers * p['idxRam'], 0)} GB"],
        [f"{es} Enterprise Security search heads", n(es * p["esCores"], 0), f"{n(es * p['esRam'], 0)} GB"],
        [f"{ah} ad-hoc search heads", n(ah * p["ahCores"], 0), f"{n(ah * p['ahRam'], 0)} GB"],
        [f"{placed['mgmt']} management servers", n(mgmt_cores, 0), f"{n(mgmt_ram, 0)} GB"],
        [f"All {sizing.servers} servers", n(sizing.cores, 0), f"{n(sizing.ram, 0)} GB"],
    ]


def _search_paragraphs(sizing):
    p = sizing.raw
    paragraphs = [
        (
            f"Enterprise Security search heads are {p['es1']} in site 1 and {p['es2']} in site 2. Each is "
            f"{p['esCores']} physical cores, which is {p['esCores'] * 2} vCPU, with {p['esRam']} GB of RAM. "
            "The published CPU specification is 16 cores. The published RAM minimum is 32 GB. Memory above that minimum is for scheduled detections and asset and identity lookups. "
            "Splunk does not support Enterprise Security on a search head cluster stretched across sites, because a site outage cannot guarantee a consistent set of runtime artifacts. "
            "Only CIM-compatible add-ons, or apps whose purpose is to work with Enterprise Security, belong on these nodes."
        )
    ]
    paragraphs.append(
        f"Ad-hoc search is {p['ah1']} search heads in site 1 and {p['ah2']} in site 2, at {p['ahCores']} cores and {p['ahRam']} GB. "
        "Enterprise Security is not installed there. "
        + (
            "The site 2 search head is what keeps search available when site 1 is down: it searches the local indexers, which already hold a searchable copy of the other site’s data. "
            if p["ah2"] else "Site 2 has no ad-hoc search head in this buy, so search during a site 1 outage is not covered. "
        )
        + "Enterprise Security detections do not run in that window unless the Enterprise Security search heads are failed over or a warm standby is brought up."
    )
    if p["es2"] == 0:
        paragraphs.append(
            f"A warm standby is three more search heads and a second deployer in site 2, kept in step with the primary cluster and not serving users while site 1 is healthy. "
            f"That raises the design from {sizing.servers} servers to {sizing.servers + 4}. Two active Enterprise Security clusters would produce two sets of notables and two sets of summaries. Do not run both as active."
        )
    elif p["es2"] >= 3:
        paragraphs.append(
            "Site 2 already has an Enterprise Security search head count large enough for its own cluster. Keep that cluster as a warm standby unless a Professional Services design says otherwise. Do not run two active Enterprise Security deployments."
        )
    paragraphs.append(
        "Search heads use site affinity and send a search to the indexers in their own site first. The link between a search head and the indexers in the other site is used when the local copy cannot answer."
    )
    return paragraphs


def _management_bullets(sizing, placed):
    p = sizing.raw
    cm = (
        f"Cluster managers: {placed['cm1']} in site 1 and {placed['cm2']} in site 2. The multisite cluster has a single manager. "
        f"A second host is the standby, so a site loss does not leave the cluster unable to place buckets. {p['cmRam']} GB gives room for the bucket count of a year of online data."
    )
    dep = (
        f"Search head cluster deployers: {placed['dep1']} in site 1 and {placed['dep2']} in site 2. A deployer has no runtime role during search. "
        "Each Enterprise Security cluster needs its own deployer. A warm-standby cluster would need its own deployer."
    )
    return [
        cm,
        dep,
        f"License manager and monitoring console: {p['lmCount']} combined host in site 1. The ingest license remains {gb(p['ingest'])} per day for the whole deployment, not {gb(p['ingest'])} per site.",
        f"Deployment servers: {placed['ds1']} in site 1 and {placed['ds2']} in site 2, so forwarders in a surviving site still receive app updates. Several thousand forwarders on one of those hosts means a larger server.",
    ]


def _network_bullets(sizing):
    p = sizing.raw
    return [
        "Dual 10 GbE on every indexer and every search head inside each site.",
        "Indexer-cluster latency under 100 milliseconds, including the link between the sites. Search-head-cluster latency under 200 milliseconds inside the site that holds the cluster. Above those points, peer recovery time grows sharply.",
        (
            f"Steady replication between the sites is about {n(sizing.cross_gb, 0)} GB/day: the raw and searchable copies that the other site must hold. "
            f"Average ingest is about {n(sizing.mbps, 0)} Mbps. Size the inter-site link for the catch-up after an outage, not for the average. A 10 GbE path is the practical choice."
        ),
        "Forwarders use indexer discovery with site affinity. They prefer the local site and overflow to the other site when the local indexers are unavailable.",
    ]


def _assumption_bullets(sizing):
    p = sizing.raw
    return [
        (
            f"Site 1 originates {n(p['site1Share'] * 100, 0)} percent of the ingest. If almost all data enters through one site, that site’s disks grow and the other site’s disks shrink. "
            + (
                f"The {sizing.n1} indexers per site still stand, because each site must be able to take {gb(p['ingest'])} per day."
                if p["acceptAll"] and sizing.n1 == sizing.n2 else
                "Recount the indexers if a site must be able to take the full daily ingest."
            )
        ),
        "About 60 enabled detections and a normal analyst load on Enterprise Security. A large rise in concurrent use, real-time search, or the asset and identity lookups means another search head in the site 1 cluster and more RAM on the existing ones.",
        "No intermediate forwarder tier, no syslog collector tier, and no Splunk SOAR cluster. SOAR, if the Premier entitlement includes it, is a separate set of servers and would itself need a site placement.",
        f"The {n(p['rawPct'], 0)} percent raw and {n(p['tsidxPct'], 0)} percent tsidx ratios hold. Confirm them with a 30-day sample before the arrays are ordered at final capacity.",
        f"Cold search past {p['hotDays']} days is occasional at {n(p['iopsMin'], 0)} IOPS per LUN, or routine at {n(p['iopsTarget'], 0)} IOPS per LUN. The terabytes are the same either way.",
        (
            f"Enterprise Security failover is out of the {sizing.servers}-server count. The warm standby in section 12 is the add for that requirement."
            if p["es2"] == 0 else
            "Enterprise Security placement follows the search-head counts in the calculator. Do not stretch a cluster across the two sites."
        ),
    ]


def _change_rows(sizing):
    p = sizing.raw
    needed = _failover_count(sizing)
    if p["es2"] == 0:
        es_row = [
            "Enterprise Security must run after site 1 is lost",
            f"Add a warm standby in site 2: 3 search heads and 1 deployer. The design becomes {sizing.servers + 4} servers. Do not stretch the active cluster and do not run a second active Enterprise Security.",
        ]
    else:
        es_row = [
            "Enterprise Security is already present in site 2",
            "Keep that cluster as a warm standby. Do not stretch the active cluster and do not run two active Enterprise Security deployments.",
        ]
    if needed and sizing.n1 < needed:
        fail_row = [
            f"A site loss and {p['failures']} indexer failures must both stay inside {n(p['rate'], 0)} GB/day",
            f"Put {needed} indexers in each site instead of {sizing.n1}.",
        ]
    else:
        fail_row = [
            f"A site loss and {p['failures']} indexer failures must both stay inside {n(p['rate'], 0)} GB/day",
            "The indexer count already covers that case, or the calculator is not sizing each site for a full site loss.",
        ]
    frozen_row = (
        ["Frozen already includes tsidx", "The buy already uses the whole-bucket archive size."]
        if p["frozenTsidx"] else
        ["Frozen must thaw without rebuilding tsidx", f"Archive the whole bucket. Plan {tb(sizing.full_frozen_one, 0)} per copy instead of {tb(sizing.frozen_one, 0)}."]
    )
    return [
        es_row,
        fail_row,
        ["Measured on-disk size is well above 50 percent of the original data", "Scale hot/warm and cold. A move from 50 percent to 70 percent is about 1.4 times the online storage."],
        ["Detections well above ~60, or data-model acceleration lagging ingest", f"Move indexers from {p['idxCores']} cores and {p['idxRam']} GB toward 48 cores and 128 GB. Add an Enterprise Security search head in site 1 if the skip rate is on the search head."],
        ["Almost all ingest enters one site", f"Recalculate that site’s LUNs and NVMe. Keep enough indexers in each site to carry {gb(p['ingest'])} per day when the other site is lost."],
        [f"Investigators routinely search the full {p['hotDays'] + p['coldDays']} days", f"Buy each cold array at {n(p['iopsTarget'], 0)} IOPS per LUN rather than {n(p['iopsMin'], 0)}."],
        frozen_row,
        ["A third site is added", "Rewrite the site factors. Two-site origin and total values do not extend by adding a site name."],
    ]


def _references(sizing):
    p = sizing.raw
    return [
        f"Splunk Enterprise, configure the site replication factor and the site search factor. Two-site example: origin:2, total:3 for replication and origin:1, total:2 for search. This design uses {_factor(p['originRaw'], p['minRaw'], p['totalRaw'])} and {_factor(p['originSearch'], p['minSearch'], p['totalSearch'])}.",
        "Splunk Enterprise Security 8.8, install in a search head cluster. Do not install Enterprise Security on a stretched search head cluster. Recover a site loss by failing the search heads over or by a warm standby. Professional Services for an Enterprise Security disaster-recovery design.",
        "Splunk Enterprise Security 8.8, minimum specifications. Search head and indexer floor: 16 physical cores, 32 GB RAM, 32 vCPU.",
        "Splunk Enterprise Security 8.8, considerations for scaling. Mid-range test point: 1 TB/day, 10 indexers, about 60 detections. Professional Services review at 1 TB/day or more.",
        "Splunk Enterprise Security, configure data models. Accelerated data model storage per year = daily volume × 3.4.",
        "Splunk Enterprise, reference hardware (10.x). Mid-range indexer: 24 physical cores or 48 vCPU, 64 GB. Hot/warm on local SSD. Cold on HDD, SAN, NAS, or NFS. Install volume at least 800 sustained IOPS. Indexer-cluster latency under 100 ms.",
        "Splunk Validated Architectures. Multisite indexer cluster with a search head cluster in a site. Enterprise Security remains a dedicated search head cluster in one site.",
    ]


def build_multisite_pptx(sizing, path):
    p = sizing.raw
    stamp = document_stamp(p)
    footer = f"{PRODUCT}  ·  {stamp}"
    placed = _place(sizing)
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    prs.core_properties.title = PRODUCT
    prs.core_properties.subject = f"On-premises CMP sizing template for {gb(p['ingest'])} per day, {stamp}"
    prs.core_properties.category = "Sizing template"

    _title_slide(prs, sizing, placed, stamp)
    _buy_slide(prs, sizing, placed, stamp, footer)
    _requirements_slide(prs, sizing, footer)
    _architecture_slide(prs, sizing, placed, footer)
    _indexer_slide(prs, sizing, footer)
    _math_slide(prs, sizing, footer)
    _storage_slide(prs, sizing, footer)
    _bom_slide(prs, sizing, placed, footer)
    _search_slide(prs, sizing, placed, footer)
    _network_slide(prs, sizing, footer)
    _change_slide(prs, sizing, footer)
    _close_slide(prs, sizing, footer)

    total = len(prs.slides)
    for index, content in enumerate(prs.slides):
        if index == 0:
            continue
        add_text(content, Inches(11.4), Inches(7.22), Inches(1.5), Inches(0.28), f"{index + 1}  /  {total}", size=11, color=P_WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    prs.save(path)


def _title_slide(prs, sizing, placed, stamp):
    p = sizing.raw
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, P_NAVY)
    add_rect(slide, 0, 0, Inches(0.18), SLIDE_H, P_TEAL)
    add_text(slide, Inches(0.7), Inches(1.35), Inches(11.5), Inches(0.35), "ON-PREMISES SIZING TEMPLATE", size=14, bold=True, color=RGBColor(0x8F, 0xC9, 0xC3))
    add_text(slide, Inches(0.7), Inches(1.85), Inches(12), Inches(1.7), "Splunk Enterprise\nand Splunk Enterprise Security\nEditions CMP", size=32, bold=True, color=P_WHITE)
    add_text(
        slide, Inches(0.7), Inches(4.15), Inches(11.5), Inches(0.7),
        f"Enterprise {p['enterpriseVersion']}   ·   Enterprise Security {p['esVersion']}   ·   {gb(p['ingest'])} per day   ·   Linux\n{stamp}",
        size=16, color=RGBColor(0xC5, 0xD0, 0xDC),
    )
    customer = (p["customer"] + "\n") if p["customer"] else ""
    add_text(
        slide, Inches(0.7), Inches(5.05), Inches(11.5), Inches(1.6),
        customer + (
            f"{sizing.n1} indexers in site 1  ·  {sizing.n2} indexers in site 2  ·  {sizing.servers} servers\n"
            f"{tb(sizing.san, 0)} cold SAN  ·  {tb(sizing.nvme_usable, 0)} hot/warm NVMe  ·  {_frozen_cover(sizing)}\n"
            f"Site 1 holds {placed['site1']} servers. Site 2 holds {placed['site2']}."
        ),
        size=16, color=P_WHITE,
    )


def _buy_slide(prs, sizing, placed, stamp, footer):
    p = sizing.raw
    status = "Inputs satisfy the two-site design rules." if sizing.ready else "Review the failed checks before ordering from these numbers."
    slide = new_slide(prs, "The design to buy", status, footer)
    cards = [
        (str(sizing.servers), f"Linux servers, {placed['site1']} in site 1 and {placed['site2']} in site 2"),
        (str(sizing.indexers), f"Indexers, {sizing.n1} per site, {p['idxCores']} cores and {p['idxRam']} GB" if sizing.n1 == sizing.n2 else f"Indexers, {sizing.n1} in site 1 and {sizing.n2} in site 2, {p['idxCores']} cores and {p['idxRam']} GB"),
        (str(p["es1"] + p["es2"] + p["ah1"] + p["ah2"]), f"Search heads: {p['es1'] + p['es2']} Enterprise Security, {p['ah1'] + p['ah2']} ad-hoc"),
        (tb(sizing.san, 0), f"Cold SAN, {tb(sizing.san1, 0)} and {tb(sizing.san2, 0)}"),
        (tb(sizing.nvme_usable, 0), "Hot/warm NVMe, usable, RAID 10, both sites"),
        (tb(sizing.frozen_all, 0), f"Frozen archive, {p['frozenCopies']} × {tb(sizing.frozen_one, 0)}"),
    ]
    card_w, card_h = Inches(3.95), Inches(1.45)
    for index, (value, label) in enumerate(cards):
        kpi(
            slide,
            Inches(0.48) + (index % 3) * (card_w + Inches(0.18)),
            Inches(1.25) + (index // 3) * (card_h + Inches(0.16)),
            card_w, card_h, value, label,
        )
    standby = (
        f"Enterprise Security failover is a warm standby, four more servers, and is not in this count of {sizing.servers}."
        if p["es2"] == 0 else
        "Enterprise Security is present in both sites. Do not run two active clusters."
    )
    add_text(
        slide, Inches(0.5), Inches(4.55), Inches(12.3), Inches(2.4),
        f"The originating site keeps {sizing.raw_origin} raw copies and {sizing.search_origin} searchable copies. "
        f"The other site keeps {sizing.raw_other} raw and {sizing.search_other} searchable. "
        f"{stamp}.\n\n"
        f"A site loss leaves site 1 at {n(sizing.per_down1, 0)} GB/day and site 2 at {n(sizing.per_down2, 0)} GB/day. "
        f"Day to day, the sites originate {n(sizing.site1_ingest, 0)} and {n(sizing.site2_ingest, 0)} GB/day.\n\n"
        + standby,
        size=14, color=P_INK,
    )


def _requirements_slide(prs, sizing, footer):
    p = sizing.raw
    slide = new_slide(prs, "Requirements this sizing is built on", "", footer)
    fill_table(
        slide, Inches(0.48), Inches(1.2), Inches(12.35), Inches(5.6),
        ["Input", "Value"],
        [
            ["Ingest", f"{gb(p['ingest'])}/day across both sites, {n(sizing.site1_ingest, 0)} GB originating in site 1 and {n(sizing.site2_ingest, 0)} GB in site 2"],
            ["Indexer rate", f"{n(p['rate'], 0)} GB/day, so a site sized for failover can take the full daily ingest"],
            ["Replication", _factor(p["originRaw"], p["minRaw"], p["totalRaw"])],
            ["Search copies", _factor(p["originSearch"], p["minSearch"], p["totalSearch"])],
            ["Hot/warm and cold", f"{p['hotDays']} days on local NVMe. {p['coldDays']} days on a SAN in that site."],
            ["Frozen", f"{p['frozenDays']} further days of the {_frozen_kind(p)}, {p['frozenCopies']} copies, off the indexers"],
            ["Enterprise Security", "Contained in site 1" if p["es2"] == 0 else f"{p['es1']} in site 1 and {p['es2']} in site 2. Not stretched."],
            ["Operating system", "64-bit Linux. The Enterprise Security search head cluster is Linux only."],
        ],
        [Inches(2.6), Inches(9.75)], font=14,
    )


def _architecture_slide(prs, sizing, placed, footer):
    p = sizing.raw
    slide = new_slide(prs, "Where each tier sits", "One multisite cluster. Enterprise Security is not a member of both sites.", footer)
    columns = [
        (0.48, f"Site 1  ·  {placed['site1']} servers", P_NAVY, [
            f"{sizing.n1} indexers",
            f"{p['idxCores']} cores, {p['idxRam']} GB",
            f"{tb(sizing.lun1, 0)} cold LUN each",
            "",
            f"{p['es1']} Enterprise Security",
            f"{_cpu(p['esCores'])}",
            f"{p['esRam']} GB RAM",
            "",
            f"{p['ah1']} ad-hoc search head",
            "Active cluster manager" if placed["cm1"] and placed["cm2"] else f"{placed['cm1']} cluster manager",
            "Deployer, license, monitoring" if placed["dep1"] else "License and monitoring",
        ]),
        (4.85, "Between the sites", P_TEAL, [
            "One multisite cluster",
            "",
            _factor(p["originRaw"], p["minRaw"], p["totalRaw"]),
            _factor(p["originSearch"], p["minSearch"], p["totalSearch"]),
            "",
            f"Replication about {n(sizing.cross_gb, 0)} GB/day",
            "Latency under 100 ms",
            "",
            "Forwarders prefer the local site",
            "Search heads use site affinity",
        ]),
        (9.22, f"Site 2  ·  {placed['site2']} servers", P_NAVY, [
            f"{sizing.n2} indexers",
            f"{p['idxCores']} cores, {p['idxRam']} GB",
            f"{tb(sizing.lun2, 0)} cold LUN each",
            "",
            f"{p['es2']} Enterprise Security",
            f"{p['ah2']} ad-hoc search head",
            "ES is not installed there" if p["es2"] == 0 else "Own cluster, not stretched",
            "",
            "Standby cluster manager" if placed["cm2"] == 1 and placed["cm1"] else f"{placed['cm2']} cluster manager",
            f"{placed['ds2']} deployment server",
            f"{tb(sizing.san2, 0)} cold SAN",
        ]),
    ]
    for x, title, color, lines in columns:
        add_round(slide, Inches(x), Inches(1.3), Inches(3.6), Inches(5.5), P_WHITE)
        add_rect(slide, Inches(x), Inches(1.3), Inches(3.6), Inches(0.55), color)
        add_text(slide, Inches(x + 0.15), Inches(1.38), Inches(3.3), Inches(0.42), title, size=14, bold=True, color=P_WHITE)
        add_text(slide, Inches(x + 0.18), Inches(2.0), Inches(3.25), Inches(4.55), "\n".join(lines), size=13, color=P_INK)


def _indexer_slide(prs, sizing, footer):
    p = sizing.raw
    title = f"{sizing.n1} indexers per site cover a site loss" if sizing.n1 == sizing.n2 else "Indexer count and a site loss"
    subtitle = (
        f"The {n(p['rate'], 0)} GB/day rating is applied to a site that has to ingest all {gb(p['ingest'])}."
        if p["acceptAll"] else
        "Each site is sized for the ingest that originates there."
    )
    slide = new_slide(prs, title, subtitle, footer)
    if sizing.n1 == sizing.n2:
        headers = ["Indexers up in the site", _local_header(sizing), _down_header(sizing)]
        rows = _peer_rows(sizing, sizing.n1, sizing.site1_ingest)
    else:
        headers = ["Site", "Indexers", "Originating ingest per indexer", "Other site down"]
        rows = [
            ["Site 1", str(sizing.n1), f"{n(sizing.per_normal1, 0)} GB/day", f"{n(sizing.per_down1, 0)} GB/day"],
            ["Site 2", str(sizing.n2), f"{n(sizing.per_normal2, 0)} GB/day", f"{n(sizing.per_down2, 0)} GB/day"],
        ]
    widths = [Inches(4.1), Inches(4.1), Inches(4.15)] if sizing.n1 == sizing.n2 else [Inches(2.2), Inches(2.2), Inches(4.0), Inches(3.95)]
    fill_table(slide, Inches(0.48), Inches(1.3), Inches(12.35), Inches(2.15), headers, rows, widths, font=14)
    body = _combined_para(sizing) + " " + (
        f"The selected indexer is {p['idxCores']} cores ({sizing.vcpu} vCPU) and {p['idxRam']} GB. "
        "Move to 48 cores and 128 GB only if detections climb well past about 60, or if data-model acceleration falls behind."
    )
    add_text(slide, Inches(0.5), Inches(3.7), Inches(12.3), Inches(3.2), body, size=15, color=P_INK)


def _math_slide(prs, sizing, footer):
    p = sizing.raw
    both = sizing.gb1 + sizing.gb2
    slide = new_slide(prs, "How the terabytes were calculated", "Same cluster math as the single-site design. The site factors place the copies.", footer)
    add_round(slide, Inches(0.48), Inches(1.25), Inches(12.35), Inches(0.85), P_NAVY)
    add_text(
        slide, Inches(0.7), Inches(1.35), Inches(12.0), Inches(0.65),
        f"{n(p['ingest'], 0)} GB/day across both sites  =  {n(both, 0)} GB for every day kept online",
        size=20, bold=True, color=P_WHITE, anchor=MSO_ANCHOR.MIDDLE,
    )
    fill_table(
        slide, Inches(0.48), Inches(2.3), Inches(12.35), Inches(4.4),
        ["Tier", "Site 1", "Site 2", "Both"],
        [
            ["Hot/warm index", tb(sizing.hot_index1, 2), tb(sizing.hot_index2, 2), tb(sizing.hot_index1 + sizing.hot_index2, 1)],
            ["Data-model summaries", tb(sizing.dma1, 1), tb(sizing.dma2, 1), tb(sizing.dma, 1)],
            ["Hot/warm total", tb(sizing.hot1, 2), tb(sizing.hot2, 2), tb(sizing.hot1 + sizing.hot2, 1)],
            ["Cold", tb(sizing.cold1, 1), tb(sizing.cold2, 1), tb(sizing.cold1 + sizing.cold2, 1)],
            ["Frozen, each copy", tb(sizing.frozen_data, 1), "Not multiplied by the site factor", f"Buy {tb(sizing.frozen_one, 0)}"],
        ],
        [Inches(3.3), Inches(2.9), Inches(3.3), Inches(2.85)], font=14,
    )


def _storage_slide(prs, sizing, footer):
    p = sizing.raw
    slide = new_slide(
        prs, "Storage to purchase",
        f"Each indexer is sized so the survivors in its site can hold that site’s copies at about {n(p['fillPct'], 0)}% full.",
        footer,
    )
    fill_table(
        slide, Inches(0.48), Inches(1.25), Inches(12.35), Inches(3.15),
        ["Pool", "Per indexer", "Site 1", "Site 2"],
        [
            ["Hot/warm NVMe, RAID 10", f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB, {tb(sizing.raid_usable, 1)} usable", tb(sizing.n1 * sizing.raid_usable, 1), tb(sizing.n2 * sizing.raid_usable, 1)],
            ["Cold SAN LUN", "One block LUN", f"{tb(sizing.lun1, 0)} × {sizing.n1} = {tb(sizing.san1, 0)}", f"{tb(sizing.lun2, 0)} × {sizing.n2} = {tb(sizing.san2, 0)}"],
            ["Frozen archive", "Not on the indexer", _frozen_cover(sizing), tb(sizing.frozen_all, 0)],
            ["Indexer OS", "2× 480 GB SSD, RAID 1", "Separate from index data", "Separate from index data"],
        ],
        [Inches(3.1), Inches(3.3), Inches(3.0), Inches(2.95)], font=13,
    )
    add_text(
        slide, Inches(0.5), Inches(4.6), Inches(12.3), Inches(2.3),
        "A site loss does not double the survivor’s disk. Each site already stores the copies the factors require.\n\n"
        f"Cold IOPS, site 1: at least {n(sizing.n1 * p['iopsMin'], 0)}, or {n(sizing.n1 * p['iopsTarget'], 0)} if search past {p['hotDays']} days is routine. "
        f"Site 2: {n(sizing.n2 * p['iopsMin'], 0)} and {n(sizing.n2 * p['iopsTarget'], 0)}. "
        "Archive once, then replicate. Do not let both sites archive the same bucket.",
        size=14, color=P_INK,
    )


def _bom_slide(prs, sizing, placed, footer):
    p = sizing.raw
    cm1, cm2 = _cm_labels(placed)
    slide = new_slide(prs, "Server bill of materials", f"{sizing.servers} Linux servers. Every Splunk host needs AVX, SSE4.2, and AES-NI.", footer)
    fill_table(
        slide, Inches(0.4), Inches(1.15), Inches(12.55), Inches(5.7),
        ["Role", "Site 1", "Site 2", "CPU", "RAM"],
        [
            ["Indexer", str(sizing.n1), str(sizing.n2), _cpu(p["idxCores"]), f"{p['idxRam']} GB"],
            ["Enterprise Security search head", str(p["es1"]), str(p["es2"]), _cpu(p["esCores"]), f"{p['esRam']} GB"],
            ["Ad-hoc search head", str(p["ah1"]), str(p["ah2"]), _cpu(p["ahCores"]), f"{p['ahRam']} GB"],
            ["Cluster manager", cm1, cm2, f"{p['cmCores']} cores", f"{p['cmRam']} GB"],
            ["Search head cluster deployer", str(placed["dep1"]), str(placed["dep2"]), f"{p['depCores']} cores", f"{p['depRam']} GB"],
            ["License manager + monitoring console", str(p["lmCount"]), "0", f"{p['lmCores']} cores", f"{p['lmRam']} GB"],
            ["Deployment server", str(placed["ds1"]), str(placed["ds2"]), f"{p['dsCores']} cores", f"{p['dsRam']} GB"],
            ["All servers", str(placed["site1"]), str(placed["site2"]), n(sizing.cores, 0), f"{n(sizing.ram, 0)} GB"],
        ],
        [Inches(3.7), Inches(1.7), Inches(1.7), Inches(3.15), Inches(2.3)], font=12,
    )


def _search_slide(prs, sizing, placed, footer):
    p = sizing.raw
    slide = new_slide(prs, "Search tier and management", "", footer)
    add_round(slide, Inches(0.48), Inches(1.25), Inches(6.2), Inches(5.55), P_WHITE)
    add_text(slide, Inches(0.7), Inches(1.4), Inches(5.8), Inches(0.4), "Enterprise Security stays in its own site", size=16, bold=True, color=P_NAVY)
    standby = (
        f"A warm standby in site 2 is 3 search heads and 1 deployer, {sizing.servers + 4} servers in all. It is not in this buy."
        if p["es2"] == 0 else
        "Site 2 already has Enterprise Security search heads. Keep them as a standby, not a second active cluster."
    )
    add_text(
        slide, Inches(0.7), Inches(1.95), Inches(5.75), Inches(4.6),
        f"{p['es1']} search heads in site 1 and {p['es2']} in site 2, {_cpu(p['esCores'])} and {p['esRam']} GB. "
        "The published CPU specification is 16 cores. The extra RAM is for detections and asset lookups.\n\n"
        "Do not stretch this cluster. A site outage cannot keep Enterprise Security artifacts consistent across a stretched cluster.\n\n"
        f"Ad-hoc search: {p['ah1']} in site 1 and {p['ah2']} in site 2. Enterprise Security is not installed.\n\n"
        + standby,
        size=13, color=P_INK,
    )
    add_round(slide, Inches(6.9), Inches(1.25), Inches(5.95), Inches(5.55), P_WHITE)
    add_text(slide, Inches(7.12), Inches(1.4), Inches(5.5), Inches(0.4), "Management", size=16, bold=True, color=P_NAVY)
    add_text(
        slide, Inches(7.12), Inches(1.95), Inches(5.5), Inches(4.6),
        f"Cluster managers: {placed['cm1']} in site 1 and {placed['cm2']} in site 2. One manager runs the multisite cluster. The second is the standby.\n\n"
        f"Deployers: {placed['dep1']} in site 1 and {placed['dep2']} in site 2. One deployer for each Enterprise Security cluster.\n\n"
        f"License and monitoring: {p['lmCount']} host in site 1. The license is {gb(p['ingest'])} per day for the whole deployment.\n\n"
        f"Deployment servers: {placed['ds1']} and {placed['ds2']}, so a surviving site still receives app updates.",
        size=13, color=P_INK,
    )


def _network_slide(prs, sizing, footer):
    p = sizing.raw
    slide = new_slide(prs, "Network", "", footer)
    items = [
        ("Inside each site", "Dual 10 GbE on every indexer and every search head. Hot and warm buckets stay on local NVMe."),
        ("Between the sites", f"Latency under 100 ms. Steady replication is about {n(sizing.cross_gb, 0)} GB/day. Size the link for catch-up after an outage, not for the {n(sizing.mbps, 0)} Mbps average."),
        ("Forwarders", "Indexer discovery with site affinity. Prefer the local site. Fail over to the other site when the local indexers are unavailable."),
        ("Search heads", "Site affinity. Search the local indexers first. Use the other site when the local copy cannot answer."),
    ]
    for index, (heading, body) in enumerate(items):
        x = Inches(0.48 + (index % 2) * 6.4)
        y = Inches(1.35 + (index // 2) * 2.7)
        add_round(slide, x, y, Inches(6.2), Inches(2.5), P_WHITE)
        add_text(slide, x + Inches(0.22), y + Inches(0.18), Inches(5.75), Inches(0.4), heading, size=18, bold=True, color=P_NAVY)
        add_text(slide, x + Inches(0.22), y + Inches(0.7), Inches(5.75), Inches(1.55), body, size=15, color=P_INK)


def _change_slide(prs, sizing, footer):
    slide = new_slide(prs, "What would change the buy", "", footer)
    fill_table(
        slide, Inches(0.4), Inches(1.18), Inches(12.55), Inches(5.7),
        ["If this is true", "Change this"],
        [[condition, change] for condition, change in _change_rows(sizing)],
        [Inches(5.5), Inches(7.05)], font=12,
    )


def _close_slide(prs, sizing, footer):
    p = sizing.raw
    slide = new_slide(prs, "Before the order", "This is a planning estimate from the calculator and published Splunk ratios, not a Professional Services sizing.", footer)
    points = [
        ("1", "Confirm the site factors and Enterprise Security placement", f"This design uses {_factor(p['originRaw'], p['minRaw'], p['totalRaw'])} and {_factor(p['originSearch'], p['minSearch'], p['totalSearch'])}. Enterprise Security stays in its own site. A disaster-recovery design for Enterprise Security is a Professional Services review."),
        ("2", "Measure the data", f"Index a sample for 30 days. If one searchable copy is far from {n(p['rawPct'] + p['tsidxPct'], 0)} percent of the original size, scale the SAN and the NVMe before the arrays are final."),
        ("3", "Hold the site-loss case", f"Do not drop below {sizing.n1} indexers in site 1 or {sizing.n2} in site 2, and do not shrink the RAID 10 volume or the cold LUN, unless the failure requirement itself changes."),
    ]
    for index, (number, heading, body) in enumerate(points):
        y = Inches(1.3 + index * 1.8)
        add_round(slide, Inches(0.48), y, Inches(12.35), Inches(1.65), P_WHITE)
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.7), y + Inches(0.48), Inches(0.62), Inches(0.62))
        circle.fill.solid()
        circle.fill.fore_color.rgb = P_NAVY
        circle.line.fill.background()
        add_text(slide, Inches(0.7), y + Inches(0.58), Inches(0.62), Inches(0.42), number, size=18, bold=True, color=P_WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, Inches(1.6), y + Inches(0.18), Inches(10.8), Inches(0.4), heading, size=16, bold=True, color=P_NAVY)
        add_text(slide, Inches(1.6), y + Inches(0.62), Inches(10.8), Inches(0.85), body, size=14, color=P_INK)

"""Word template for Splunk Enterprise and Enterprise Security Editions CMP."""

from __future__ import annotations

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn as wqn
from docx.shared import Cm, Pt as DocPt, RGBColor as DocRGB

from template.text import (
    PRODUCT, ah_label, ah_runs, document_stamp, es_label, es_runs, frozen_phrase,
    gb, long_datetime, management_count, n, roles, tb,
)

NAVY = "0F2C4C"
TEAL = "0E6E6E"
INK = "1F2937"
MUTED = "5C6B7A"
WHITE = "FFFFFF"
ZEBRA = "F4F7FA"


def _font(run, size=11, bold=False, color=INK):
    run.font.name = "Calibri"
    run._element.rPr.rFonts.set(wqn("w:eastAsia"), "Calibri")
    run.font.size = DocPt(size)
    run.bold = bold
    run.font.color.rgb = DocRGB.from_string(color)


def _shade(cell, color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(wqn("w:val"), "clear")
    shd.set(wqn("w:color"), "auto")
    shd.set(wqn("w:fill"), color)
    tc_pr.append(shd)


def _borders(cell, color="D5DDE6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{edge}")
        el.set(wqn("w:val"), "single")
        el.set(wqn("w:sz"), "4")
        el.set(wqn("w:space"), "0")
        el.set(wqn("w:color"), color)
        borders.append(el)
    tc_pr.append(borders)


def _margins(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for edge, val in (("top", 60), ("left", 80), ("bottom", 60), ("right", 80)):
        node = OxmlElement(f"w:{edge}")
        node.set(wqn("w:w"), str(val))
        node.set(wqn("w:type"), "dxa")
        mar.append(node)
    tc_pr.append(mar)


def _para(doc, text, size=11, bold=False, color=INK, before=0, after=8):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = DocPt(before)
    p.paragraph_format.space_after = DocPt(after)
    p.paragraph_format.line_spacing = 1.12
    run = p.add_run(text)
    _font(run, size, bold, color)
    return p


def _bullet(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.0)
    p.paragraph_format.first_line_indent = Cm(-0.4)
    p.paragraph_format.space_before = DocPt(1)
    p.paragraph_format.space_after = DocPt(3)
    p.paragraph_format.line_spacing = 1.08
    run = p.add_run("•  " + text)
    _font(run, 11, False, INK)


def _heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    p.paragraph_format.space_before = DocPt(16 if level == 1 else 12)
    p.paragraph_format.space_after = DocPt(6)
    for run in p.runs:
        _font(run, 16 if level == 1 else 13, True, NAVY)


def _label(doc, text):
    _para(doc, text, size=12, bold=True, color=NAVY, before=8, after=4)


def _table(doc, headers, rows, widths):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    total = int(sum(widths) * 1440 / 2.54)
    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(wqn("w:w"), str(total))
    tbl_w.set(wqn("w:type"), "dxa")
    tbl_pr.append(tbl_w)
    layout = OxmlElement("w:tblLayout")
    layout.set(wqn("w:type"), "fixed")
    tbl_pr.append(layout)

    def paint(row, values, header=False, zebra=False):
        tr_pr = row._tr.get_or_add_trPr()
        tr_pr.append(OxmlElement("w:cantSplit"))
        for i, value in enumerate(values):
            cell = row.cells[i]
            cell.text = ""
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_before = DocPt(0)
            paragraph.paragraph_format.space_after = DocPt(0)
            run = paragraph.add_run(str(value))
            if header:
                _font(run, 10, True, WHITE)
                _shade(cell, NAVY)
                _borders(cell, NAVY)
            else:
                _font(run, 10, False, INK)
                _shade(cell, ZEBRA if zebra else WHITE)
                _borders(cell, "E2E8EF")
            _margins(cell)
            cell.width = Cm(widths[i])

    paint(table.rows[0], headers, header=True)
    for index, values in enumerate(rows):
        paint(table.rows[index + 1], values, zebra=index % 2 == 1)
    grid = table._tbl.find(wqn("w:tblGrid"))
    if grid is not None:
        for child in list(grid):
            grid.remove(child)
        for width in widths:
            col = OxmlElement("w:gridCol")
            col.set(wqn("w:w"), str(int(width * 1440 / 2.54)))
            grid.append(col)
    return table


def _footer(paragraph, text):
    run = paragraph.add_run(text + "    ")
    _font(run, 9, False, MUTED)
    run2 = paragraph.add_run()
    begin = OxmlElement("w:fldChar")
    begin.set(wqn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(wqn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(wqn("w:fldCharType"), "end")
    run2._r.append(begin)
    run2._r.append(instr)
    run2._r.append(end)
    _font(run2, 9, False, MUTED)


def _cpu(cores):
    return f"{cores} cores ({cores * 2} vCPU)"


def build_docx(sizing, path):
    p = sizing.raw
    stamp = document_stamp(p)
    prepared = long_datetime(p.get("generatedAt"))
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
    _footer(
        section.footer.paragraphs[0],
        f"{PRODUCT}  ·  {p['site']}  ·  {prepared}  ·  ",
    )
    section.first_page_footer.paragraphs[0].text = ""

    _para(doc, "ON-PREMISES SIZING TEMPLATE", size=11, bold=True, color=TEAL, before=36, after=8)
    _para(doc, "Splunk Enterprise", size=28, bold=True, color=NAVY, after=0)
    _para(doc, "and Splunk Enterprise Security", size=22, bold=True, color=NAVY, before=0, after=0)
    _para(doc, "Editions CMP", size=22, bold=True, color=NAVY, before=0, after=12)
    version_line = (
        f"Enterprise {p['enterpriseVersion']}  ·  Enterprise Security {p['esVersion']}  ·  "
        f"{gb(p['ingest'])} per day  ·  Linux"
    )
    _para(doc, version_line, size=14, color=MUTED, after=2)
    _para(doc, stamp, size=14, bold=True, color=NAVY, after=8)
    if p["customer"]:
        _para(doc, p["customer"], size=14, bold=True, color=NAVY, after=8)
    _para(
        doc,
        f"Design from the calculator: {sizing.indexers} {tier_name(sizing)} indexers, "
        f"{es_label(sizing)}, {ah_label(sizing)}, cold data on SAN, "
        f"frozen data on separate archive storage.",
        size=12, after=16,
    )
    _table(doc, ["", ""], [
        ["Servers", f"{sizing.servers}"],
        ["Indexers", f"{sizing.indexers}  ·  {p['idxCores']} cores, {p['idxRam']} GB"],
        ["Search", f"{es_label(sizing)}  ·  {ah_label(sizing)}"],
        ["Hot/warm", f"{tb(sizing.nvme_usable, 0)} usable NVMe, RAID 10, on the indexers"],
        ["Cold", f"{tb(sizing.san, 0)} usable SAN"],
        ["Frozen", frozen_phrase(sizing)],
        ["Ingest with the failure count down", f"{n(sizing.per_fail, 0)} GB/day on each remaining peer"],
    ], [6.2, 11.2])
    status = "Inputs satisfy the design rules." if sizing.ready else "Review the failed checks in section 1 before using these numbers."
    _para(
        doc,
        f"{stamp}. Planning estimate from published Splunk sizing ratios. {status} "
        "Enterprise Security at 1 TB/day is the point at which Splunk asks for a Professional Services review.",
        size=10, color=MUTED, before=14,
    )
    doc.add_page_break()

    _heading(doc, "1.  Recommendation")
    if not sizing.ready:
        _para(doc, "These inputs do not satisfy the design rules. The numbers below still follow the formulas, and the failed checks are listed here.", before=0)
        _table(doc, ["Check", "Result"], [
            [name, "Pass" if ok else detail] for name, ok, detail in sizing.checks
        ], [8.0, 9.4])
    _para(doc, recommendation(sizing))
    _para(doc, es_runs(sizing) + " " + ah_runs(sizing))
    _para(doc, failure_intro(sizing))

    _heading(doc, "2.  Requirements")
    frozen_kind = "raw journal and tsidx" if p["frozenTsidx"] else "raw journal only"
    _table(doc, ["Input", "Value"], [
        ["Platform", f"Splunk Enterprise {p['enterpriseVersion']}, Enterprise Security {p['esVersion']}, Editions CMP, on premises"],
        ["Operating system", "64-bit Linux. Enterprise Security search head clusters are supported on Linux only."],
        ["Daily ingest", f"{gb(p['ingest'])}"],
        ["Indexer design rate", f"{n(p['rate'], 0)} GB/day"],
        ["Hot/warm retention", f"{p['hotDays']} days, local SSD, hardware RAID 10"],
        ["Cold retention", f"{p['coldDays']} days, SAN LUN on each indexer"],
        ["Searchable online", f"{p['hotDays'] + p['coldDays']} days ({p['hotDays']} + {p['coldDays']})"],
        ["Frozen archive", f"{p['frozenDays']} days after cold, {frozen_kind}, {p['frozenCopies']} copies"],
        ["Replication factor", str(p["rf"])],
        ["Search factor", str(p["sf"])],
        ["Topology", "Single site. Indexer cluster plus an Enterprise Security search tier."],
    ], [5.0, 12.4])
    _para(
        doc,
        f"Enterprise Security 8.x is documented as compatible with Splunk Enterprise 9.2 and later, which covers {p['enterpriseVersion']}. Every Splunk server needs a CPU with AVX, SSE4.2, and AES-NI.",
        before=8,
    )

    _heading(doc, "3.  Architecture")
    _para(doc, architecture_intro(sizing))
    _table(doc, ["Tier", "What it does", "Where it runs"], [
        ["Collection", "Universal forwarders send data to the indexers.", "Not sized here. No intermediate forwarder tier."],
        ["Indexing", "Parse, index, replicate, and search.", f"{sizing.indexers} indexers, replication factor {p['rf']}, search factor {p['sf']}."],
        ["Hot/warm", f"Newest {p['hotDays']} days, including data-model summaries.", "Local NVMe, RAID 10, on each indexer."],
        ["Cold", f"Next {p['coldDays']} days. Still searchable.", f"{tb(sizing.cold_lun, 0)} block LUN per indexer, on a SAN."],
        ["Frozen", f"{p['frozenDays']} days of {frozen_kind} after data leaves cold.", f"{p['frozenCopies']} archives, NAS or object storage. Not on the indexers."],
        ["Enterprise Security search", "Detections, notables, dashboards.", es_where(sizing)],
        ["Ad-hoc search", "Interactive search and non-security apps.", ah_where(sizing)],
        ["Management", "Cluster coordination, apps, license, monitoring, forwarders.", f"{management_count(sizing)} servers, listed in the bill of materials."],
    ], [3.6, 6.6, 7.2])

    _heading(doc, "4.  Indexers and failure")
    _para(doc, indexer_count_para(sizing))
    peer_rows = [
        [f"{sizing.indexers} (normal)", f"{n(sizing.per_up, 0)} GB/day", rate_result(sizing.per_up, p["rate"])],
    ]
    if sizing.indexers > 1:
        peer_rows.append([f"{sizing.indexers - 1} (one indexer down)", f"{n(sizing.per_one, 0)} GB/day", rate_result(sizing.per_one, p["rate"])])
    if p["failures"] not in (0, 1) and sizing.indexers > p["failures"]:
        peer_rows.append([
            f"{sizing.indexers - p['failures']} ({p['failures']} indexers down)",
            f"{n(sizing.per_fail, 0)} GB/day",
            rate_result(sizing.per_fail, p["rate"]),
        ])
    _table(doc, ["Peers available", "Ingest per peer", f"Against the {n(p['rate'], 0)} GB/day rating"], peer_rows, [5.2, 4.2, 8.0])
    _para(doc, ceiling_para(sizing), before=8)
    _para(doc, indexer_class_para(sizing))
    _para(doc, vm_para(sizing))

    _heading(doc, "5.  Storage calculation")
    _para(doc, "Splunk’s planning ratio for mixed data is about 15 percent of the original size for the compressed raw journal and about 35 percent for the tsidx files. Across an indexer cluster the raw journal is stored once per replication copy, and the tsidx files are stored once per searchable copy. This template uses the percentages entered in the calculator.")
    _label(doc, "Cluster footprint per retained day")
    _para(doc, (
        f"{n(p['ingest'], 0)} GB × ({n(p['rawPct'], 0)}% × replication factor {p['rf']} + "
        f"{n(p['tsidxPct'], 0)}% × search factor {p['sf']}) = {n(sizing.gb_per_day, 0)} GB per day."
    ))
    _para(doc, dma_para(sizing))
    _table(doc, ["Tier", "Days", "Data", "What the fill limit means"], [
        ["Hot/warm index data", str(p["hotDays"]), tb(sizing.hot_index, 1), "Included in the hot/warm buy below"],
        ["Data-model summaries", f"up to {p['dmaDays']} days", tb(sizing.dma, 1), "On the hot/warm NVMe, not on cold"],
        ["Hot/warm total", str(p["hotDays"]), tb(sizing.hot_total, 1), "Buy is sized from this figure"],
        ["Cold", str(p["coldDays"]), tb(sizing.cold, 1), "SAN usable capacity is larger, for rebuild"],
        ["Online searchable", str(p["hotDays"] + p["coldDays"]), tb(sizing.online, 1), "Hot/warm plus cold"],
        ["Frozen, one copy", str(p["frozenDays"]), tb(sizing.frozen_data, 1), f"Provision {tb(sizing.frozen_one, 0)}"],
    ], [4.6, 2.8, 2.8, 7.2])
    _para(doc, "The 15 percent and 35 percent figures are Splunk’s syslog-style ballpark for a cluster. Verbose JSON or Windows XML can land higher. If a 30-day sample shows one searchable copy at about 70 percent of the original size instead of 50 percent, multiply the hot/warm and cold figures by about 1.4. Frozen raw-journal capacity moves with the measured raw ratio rather than with the tsidx ratio.", before=8)

    _heading(doc, "5.1  Why each indexer disk is larger than an even share", 2)
    _para(doc, disk_reason(sizing))
    _para(doc, survivor_para(sizing))
    _para(doc, kept_para(sizing))

    _heading(doc, "6.  Storage to buy")
    _table(doc, ["Pool", "Layout", "Capacity to purchase"], [
        ["Hot/warm, each indexer", f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB enterprise NVMe, hardware RAID 10", f"{tb(sizing.raid_usable, 1)} usable per indexer"],
        ["Hot/warm, cluster", f"{sizing.indexers} indexers × {p['nvmeCount']} drives", f"{sizing.nvme_drives} drives, {tb(sizing.nvme_raw, 0)} raw, {tb(sizing.nvme_usable, 0)} usable"],
        ["Cold, each indexer", "One block LUN, Fibre Channel or iSCSI", f"{tb(sizing.cold_lun, 0)} usable"],
        ["Cold, cluster", f"{sizing.indexers} LUNs", f"{tb(sizing.san, 0)} usable"],
        ["Frozen, each copy", "NAS or object storage", tb(sizing.frozen_one, 0)],
        ["Frozen, all copies", f"{p['frozenCopies']} separate systems", tb(sizing.frozen_all, 0)],
        ["Indexer operating system", "2× 480 GB SSD, RAID 1, per indexer", "Separate from index data"],
    ], [4.4, 7.4, 5.6])
    _label(doc, "Hot/warm")
    _bullet(doc, "Hardware RAID 10. Striping supplies the IOPS. Mirroring keeps a single drive failure from taking the indexer out of the cluster and forcing a multi-terabyte fix-up. Replication factor 3 still protects the data if the whole peer dies.")
    if abs(p["nvmeTb"] - 15.36) < 0.01 and p["nvmeCount"] == 4:
        _bullet(doc, "If 15.36 TB NVMe drives are not available, 8× 7.68 TB NVMe in RAID 10 is the same 30.72 TB usable.")
    _bullet(doc, "If the NVMe drives do not sit behind a RAID controller, build the same RAID 10 with the server’s NVMe RAID feature.")
    _bullet(doc, "Keep hot and warm buckets on local disk. Do not place them on NFS. Data-model summaries use this same volume.")
    _bullet(doc, "The operating system and $SPLUNK_HOME stay on the RAID 1 SSD pair. The Splunk install volume needs at least 800 sustained IOPS. Indexing stops when a volume drops below 5 GB free.")
    _label(doc, "Cold")
    _bullet(doc, "Cold is online and searchable. Each indexer mounts only its own LUN. The path is that peer’s coldPath.")
    _bullet(doc, "Present the LUN as block storage, Fibre Channel or iSCSI, and format it on the indexer. NFS is supported for cold. A block LUN is the predictable way to hold the IOPS, and searches against NFS are slower.")
    _bullet(doc, f"Each LUN must sustain at least {n(p['iopsMin'], 0)} IOPS while all {sizing.indexers} indexers are active. That is {n(sizing.indexers * p['iopsMin'], 0)} IOPS on the array. Size for {n(p['iopsTarget'], 0)} IOPS per LUN, {n(sizing.indexers * p['iopsTarget'], 0)} IOPS on the array, if investigators routinely search past {p['hotDays']} days.")
    _bullet(doc, "A cold volume that stalls still affects the indexer, because Splunk keeps managing that path after buckets roll.")
    _label(doc, "Frozen")
    _bullet(doc, "When a bucket leaves cold, the indexer writes one archive copy and then deletes the bucket. The replication factor does not apply to that archive.")
    if p["frozenTsidx"]:
        _bullet(doc, f"This design archives the whole bucket so a later thaw skips a rebuild. That is {tb(sizing.frozen_one, 0)} per copy.")
    else:
        _bullet(doc, f"Archiving the whole bucket, raw data plus tsidx, so a later thaw skips a rebuild, is {tb(sizing.full_frozen_one, 0)} per copy instead of {tb(sizing.frozen_one, 0)}.")
    _bullet(doc, f"Keep the {p['frozenCopies']} copies of {tb(sizing.frozen_one, 0)} on separate systems. Keep the archive off the cold performance pool so archive capacity does not compete with cold IOPS.")

    _heading(doc, "7.  Server bill of materials")
    _para(doc, server_intro(sizing))
    search_roles = {"Indexer", "Enterprise Security search head", "Ad-hoc search head"}
    bom_rows = []
    for role, qty, cores, ram, disk in roles(sizing):
        cpu = _cpu(cores) if role in search_roles else f"{cores} cores"
        bom_rows.append([role, str(qty), cpu, f"{ram} GB", disk])
    _table(doc, ["Role", "Qty", "CPU", "RAM", "Disk"], bom_rows, [4.2, 1.3, 3.3, 1.8, 6.8])
    _label(doc, "Compute")
    groups = compute_groups(sizing)
    _table(doc, ["Group", "Cores", "RAM"], groups, [9.0, 4.2, 4.2])

    _heading(doc, "8.  Search tier")
    for paragraph in search_paragraphs(sizing):
        _para(doc, paragraph)

    _heading(doc, "9.  Management tier")
    for bullet in management_bullets(sizing):
        _bullet(doc, bullet)

    _heading(doc, "10.  Network")
    _bullet(doc, "Dual 10 GbE on every indexer and every search head, one network for Splunk traffic and one for management.")
    _bullet(doc, f"Average ingest is about {n(sizing.mbps, 0)} Mbps. The 10 GbE requirement is there for replication and for rebuilding a peer, which moves on the order of {tb(sizing.steady_hot, 0)} of hot/warm plus {tb(sizing.steady_cold, 0)} of cold per indexer in steady state.")
    _bullet(doc, "Indexer-cluster latency under 100 milliseconds. Search-head-cluster latency under 200 milliseconds. Above those points, peer recovery time grows sharply.")
    _bullet(doc, "Management servers can use 1 GbE. Use 10 GbE on the monitoring console if it shares a network with the indexers.")

    _heading(doc, "11.  Assumptions")
    _bullet(doc, "One site. A second site for disaster recovery changes the replication layout, the search head cluster, and the server count.")
    _bullet(doc, "About 60 enabled detections and a normal analyst load on Enterprise Security. A large rise in concurrent ad-hoc search, real-time search, or the size of the asset and identity lookups means another Enterprise Security search head and more RAM on the existing ones.")
    _bullet(doc, "No intermediate forwarder tier, no syslog collector tier, and no Splunk SOAR cluster. SOAR, if the Premier entitlement includes it, is a separate set of servers.")
    _bullet(doc, f"The {n(p['rawPct'], 0)} percent raw and {n(p['tsidxPct'], 0)} percent tsidx ratios hold for the mix of data. Confirm them with a 30-day sample before the arrays are ordered at final capacity.")
    _bullet(doc, f"Cold search past {p['hotDays']} days is occasional at {n(p['iopsMin'], 0)} IOPS per LUN, or routine at {n(p['iopsTarget'], 0)} IOPS per LUN. The capacity in terabytes is the same either way.")
    _bullet(doc, "The deployment server specification assumes a moderate forwarder count.")

    _heading(doc, "12.  What would change this design")
    _table(doc, ["Condition", "What to change"], change_rows(sizing), [6.4, 11.0])

    _heading(doc, "13.  References")
    _bullet(doc, "Splunk Enterprise Security 8.8, minimum specifications for a production deployment. Search head and indexer floor: 16 physical cores, 32 GB RAM.")
    _bullet(doc, "Splunk Enterprise Security 8.8, considerations for scaling deployments. Mid-range test point: 1 TB/day, 10 indexers, about 60 detections. Professional Services review at 1 TB/day or more.")
    _bullet(doc, "Splunk Enterprise Security, configure data models. Accelerated data model storage per year = daily volume × 3.4.")
    _bullet(doc, "Splunk Enterprise Security, performance reference. Published ingest tests used indexers with 16 CPU cores and 32 GB of RAM.")
    _bullet(doc, "Splunk Enterprise, reference hardware (10.x capacity manual). Minimum indexer: 12 physical cores or 24 vCPU, 12 GB. Mid-range indexer: 24 physical cores or 48 vCPU, 64 GB. High-performance indexer: 48 physical cores or 96 vCPU, 128 GB. Enterprise Security requires at least 32 GB on each indexer. Hot/warm on SSD. Cold on HDD, SAN, NAS, or NFS. Frozen on SAN, NAS, or HDD.")
    _bullet(doc, "Splunk Enterprise, indexer cluster storage guidance. Planning split for the cluster example: raw data about 15 percent of original size, tsidx about 35 percent. Raw copies follow the replication factor. Searchable copies follow the search factor.")
    _bullet(doc, "Splunk Validated Architectures. Category C13: Enterprise Security on a dedicated search head cluster. Additional search heads or search head clusters are how premium-app workloads stay isolated. Each search head cluster has its own deployer.")
    _para(doc, "This document is a planning estimate produced from the online calculator inputs. It is not a Splunk Professional Services sizing. Confirm the design with Splunk before the hardware order, and confirm the compression ratio with a sample of the data that will actually be indexed.", size=10, color=MUTED, before=8)
    _para(doc, stamp, size=11, bold=True, color=NAVY, before=8)

    core = doc.core_properties
    core.title = PRODUCT
    core.subject = f"On-premises CMP sizing template for {gb(p['ingest'])} per day, {stamp}"
    core.category = "Sizing template"
    core.comments = f"Generated from the online calculator. {stamp}. Splunk SOAR is not included."
    doc.save(path)


def tier_name(sizing):
    return sizing.tier.lower()


def recommendation(sizing):
    p = sizing.raw
    return (
        f"Buy {sizing.servers} Linux servers and three storage pools. "
        f"{sizing.indexers} indexers run the Splunk {tier_name(sizing)} specification, "
        f"{p['idxCores']} physical cores and {p['idxRam']} GB of RAM. "
        f"Each indexer keeps {p['hotDays']} days of hot and warm data on local NVMe in hardware RAID 10, "
        f"and mounts one {tb(sizing.cold_lun, 0)} SAN LUN for {p['coldDays']} days of cold data. "
        f"Frozen data, a further {p['frozenDays']} days, is written off the indexers to "
        f"{p['frozenCopies']} separate {tb(sizing.frozen_one, 0)} archives."
    )


def failure_intro(sizing):
    p = sizing.raw
    base_capacity = sizing.base * p["rate"]
    if p["spares"]:
        spare = (
            f"{p['spares']} further indexers are included so that a {p['failures']}-peer failure "
            f"still leaves every remaining indexer at or under {n(p['rate'], 0)} GB/day. "
        )
    else:
        spare = "No spare indexers were added on top of that count. "
    storage = (
        "Storage per indexer was calculated for that failure case on the pre-spare count and was not reduced when the spare indexers were added."
        if p["sizeFromBase"]
        else "Storage per indexer was divided across every indexer, including the spares."
    )
    return (
        f"The cluster is rated at {n(p['rate'], 0)} GB/day per indexer. "
        f"{sizing.base} peers would carry {gb(p['ingest'])} per day at that rate "
        f"({sizing.base} × {n(p['rate'], 0)} GB = {n(base_capacity, 0)} GB of indexer capacity). "
        + spare + storage
    )


def architecture_intro(sizing):
    return (
        "This is the Splunk Validated Architecture single-site pattern with an indexer cluster and a search head cluster "
        "(category C13 once Enterprise Security is included). Enterprise Security is installed on its own search tier. "
        "A separate search tier exists because searches and apps that are not part of Enterprise Security do not belong on that cluster. "
        + es_runs(sizing)
    )


def es_where(sizing):
    p = sizing.raw
    cores = f"{p['esCores']} cores ({p['esCores'] * 2} vCPU), {p['esRam']} GB"
    if p["esMode"] == "single":
        return f"1 search head, {cores}. Linux only."
    return f"{p['esCount']}-node search head cluster, {cores}. Linux only."


def ah_where(sizing):
    p = sizing.raw
    cores = f"{p['ahCores']} cores, {p['ahRam']} GB"
    if p["ahMode"] == "single":
        return f"1 standalone search head, {cores}. Enterprise Security is not installed."
    return f"{p['ahCount']}-node search head cluster, {cores}. Enterprise Security is not installed."


def rate_result(value, rate):
    if value != value:
        return "Not enough peers"
    if value <= rate + 1e-9:
        return "Inside the rating"
    return "Above the rating"


def indexer_count_para(sizing):
    p = sizing.raw
    return (
        f"{sizing.base} indexers is the smallest whole number that keeps a {gb(p['ingest'])} per day workload "
        f"at or under {n(p['rate'], 0)} GB/day "
        f"({sizing.base} × {n(p['rate'], 0)} GB = {n(sizing.base * p['rate'], 0)} GB of indexer capacity). "
        + (
            f"{p['spares']} more indexers are added on top of that count so the same rating still holds when "
            f"{p['failures']} peers are down."
            if p["spares"]
            else "No spare indexers are added on top of that count."
        )
    )


def ceiling_para(sizing):
    p = sizing.raw
    return (
        f"{n(p['rate'], 0)} gigabytes per day is a design ceiling, not a product limit. "
        "Enterprise Security’s published mid-range test is about 100 GB/day per indexer. "
        "The Enterprise Security reference band of 100–150 GB/day was measured on 16 cores and 32 GB. "
        "A much larger Enterprise Security test reached about 188 GB/day per indexer and already showed a 4.9 percent skipped-search rate. "
        f"Plan to {n(p['rate'], 0)}. Do not plan a production deployment at the 188 GB/day point."
    )


def indexer_class_para(sizing):
    p = sizing.raw
    return (
        f"The selected indexer is the {tier_name(sizing)} build: {p['idxCores']} physical cores "
        f"({sizing.vcpu} vCPU at 2 GHz or faster) and {p['idxRam']} GB of RAM. "
        "Splunk’s reference builds are 12 cores (24 vCPU), 24 cores (48 vCPU), and 48 cores (96 vCPU). "
        "The platform RAM minimum is 12 GB. Enterprise Security requires at least 32 GB on each indexer. "
        "Mid-range is 64 GB and high-performance is 128 GB. "
        "The 100–150 GB/day Enterprise Security results were measured on 16 cores and 32 GB. "
        "Move to 48 cores and 128 GB if enabled detections move well past the roughly 60 in the mid-range test, "
        "or if data-model acceleration falls behind and scheduled searches start skipping."
    )


def vm_para(sizing):
    p = sizing.raw
    return (
        f"If the indexers are virtual machines, reserve the {p['idxCores']} cores and {p['idxRam']} GB. "
        "Do not oversubscribe them. A virtual indexer ingests about 10 to 15 percent more slowly than the same specification on bare metal."
    )


def dma_para(sizing):
    p = sizing.raw
    base = p["ingest"] * p["dmaFactor"] * (p["dmaDays"] / 365) / 1000
    if p["dmaTimesSf"]:
        return (
            f"Enterprise Security data-model summaries add daily gigabytes × {n(p['dmaFactor'], 1)} "
            f"scaled to {p['dmaDays']} days on the indexer tier. Before the search factor that is {tb(base, 1)}. "
            f"Summaries live on the fast disk with each searchable copy, so the hot/warm total uses {tb(sizing.dma, 1)} "
            f"({tb(base, 1)} times search factor {p['sf']}). Volumes are then sized so they stay near {n(p['fillPct'], 0)} percent full."
        )
    return (
        f"Enterprise Security data-model summaries add {tb(sizing.dma, 1)} on the indexer tier. "
        "The calculator is not multiplying summaries by the search factor. "
        f"Volumes are then sized so they stay near {n(p['fillPct'], 0)} percent full."
    )


def disk_reason(sizing):
    even_hot = sizing.hot_total / sizing.sizing_peers if sizing.sizing_peers else float("nan")
    even_cold = sizing.cold / sizing.sizing_peers if sizing.sizing_peers else float("nan")
    return (
        f"An even split of {tb(sizing.hot_total, 1)} across {sizing.sizing_peers} indexers is about {tb(even_hot, 0)} of hot/warm data each, "
        f"and an even split of {tb(sizing.cold, 1)} of cold is about {tb(even_cold, 0)} each. "
        "That split does not survive a peer failure. When an indexer is down, the cluster rebuilds the missing copies onto the survivors. "
        "Splunk requires each peer to have room for the replicas it may be asked to store, not only for the data it indexed itself."
    )


def survivor_para(sizing):
    p = sizing.raw
    hot_on_survivor = sizing.hot_total / sizing.survivors if sizing.survivors else float("nan")
    cold_on_survivor = sizing.cold / sizing.survivors if sizing.survivors else float("nan")
    return (
        f"The per-indexer volumes were sized for {sizing.survivors} survivors of the {sizing.sizing_peers}-indexer sizing count, "
        f"with volumes still near {n(p['fillPct'], 0)} percent full. "
        f"Hot/warm on each survivor would hold about {tb(hot_on_survivor, 0)} of data and needs about {tb(sizing.hot_required, 1)} of usable space. "
        f"Cold on each survivor would hold about {tb(cold_on_survivor, 0)} and needs about {tb(sizing.cold_required, 0)}, "
        f"rounded to a {tb(sizing.cold_lun, 0)} LUN. "
        f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB NVMe in RAID 10 provides {tb(sizing.raid_usable, 2)} usable, "
        f"which {'covers' if sizing.hot_fits else 'does not cover'} the {tb(sizing.hot_required, 1)} hot/warm case."
    )


def kept_para(sizing):
    p = sizing.raw
    if p["sizeFromBase"]:
        intro = "Those same volumes were kept when the spare indexers were added. They were not divided by the final indexer count. "
    else:
        intro = "The volumes use every indexer, including the spares. "
    return (
        intro
        + f"With {sizing.indexers} peers, a {p['failures']}-indexer failure leaves {sizing.indexers - p['failures']} survivors, "
        + f"so the fill is {tb(sizing.fail_hot, 0)} of hot/warm on a {tb(sizing.raid_usable, 1)} volume, "
        + f"and {tb(sizing.fail_cold, 0)} of cold on a {tb(sizing.cold_lun, 0)} LUN. "
        + f"Steady state is lower again, about {tb(sizing.steady_hot, 0)} and {tb(sizing.steady_cold, 0)}."
    )


def server_intro(sizing):
    return (
        f"{sizing.servers} Linux servers. Search heads, indexers, and the cluster managers are dedicated. "
        "The license manager and the monitoring console share one host, which is a normal combination at this size. "
        "The deployment server stays on its own host because it scales with the number of forwarders."
    )


def compute_groups(sizing):
    p = sizing.raw
    rows = [
        [f"{sizing.indexers} indexers", n(sizing.indexers * p["idxCores"], 0), f"{n(sizing.indexers * p['idxRam'], 0)} GB"],
        [es_label(sizing), n(p["esCount"] * p["esCores"], 0), f"{n(p['esCount'] * p['esRam'], 0)} GB"],
        [ah_label(sizing), n(p["ahCount"] * p["ahCores"], 0), f"{n(p['ahCount'] * p['ahRam'], 0)} GB"],
        [
            f"{management_count(sizing)} management servers",
            n(p["cmCount"] * p["cmCores"] + p["depCount"] * p["depCores"] + p["lmCount"] * p["lmCores"] + p["dsCount"] * p["dsCores"], 0),
            f"{n(p['cmCount'] * p['cmRam'] + p['depCount'] * p['depRam'] + p['lmCount'] * p['lmRam'] + p['dsCount'] * p['dsRam'], 0)} GB",
        ],
        [f"All {sizing.servers} servers", n(sizing.cores, 0), f"{n(sizing.ram, 0)} GB"],
    ]
    return rows


def search_paragraphs(sizing):
    p = sizing.raw
    es_shape = "one search head" if p["esMode"] == "single" else f"the {p['esCount']}-node search head cluster"
    paragraphs = [
        (
            f"Enterprise Security is installed only on {es_shape}. Each search head is "
            f"{p['esCores']} physical cores, which is {p['esCores'] * 2} vCPU, with {p['esRam']} GB of RAM. "
            "The published RAM minimum is 32 GB. The memory above that minimum is for scheduled detections and asset and identity lookups. "
            "Only CIM-compatible add-ons, or apps whose purpose is to work with Enterprise Security, belong on these nodes. "
            "The search tier forwards its internal logs to the indexers."
        )
    ]
    if p["ahMode"] == "single":
        paragraphs.append(
            "The separate search head is required by the way the validated architecture isolates premium apps, "
            "once anyone searches outside Enterprise Security. Ad-hoc search, reports, and non-security apps run there. "
            "Enterprise Security does not. The platform minimum for a search head that is not running Enterprise Security is 16 cores and 12 GB, "
            f"with at least 300 GB of disk. This host is specified at {p['ahCores']} cores, {p['ahRam']} GB, and 1 TB. "
            "One core is used per running search, so the host queues once roughly 20 historical searches are in flight."
        )
        paragraphs.append(
            "A single ad-hoc search head does not survive its own failure. If ad-hoc search has to stay up through a host outage, "
            "replace that one server with its own three-node search head cluster and give that cluster its own deployer. "
            "Do not add those nodes to the Enterprise Security cluster."
        )
    else:
        paragraphs.append(
            f"Ad-hoc search runs on its own {p['ahCount']}-node cluster at {p['ahCores']} cores and {p['ahRam']} GB. "
            "Enterprise Security is not installed there. That cluster needs its own deployer. "
            "Do not add those nodes to the Enterprise Security cluster."
        )
    paragraphs.append(
        "A busy ad-hoc tier on top of the Enterprise Security tier is the workload that shows up first as indexer CPU and skipped searches. "
        f"Watch those before adding another ad-hoc node or moving the indexers to 48 cores and 128 GB."
    )
    return paragraphs


def management_bullets(sizing):
    p = sizing.raw
    return [
        f"Cluster managers: {p['cmCount']} hosts, active and standby when two are deployed. A cluster manager outage does not stop search immediately, but the cluster stops fixing buckets until a manager returns. {p['cmRam']} GB gives room for the bucket count that a year of online data produces. Keep bucket size on the high-volume setting so low-volume indexes do not create a bucket for every indexer every day.",
        f"Search head cluster deployers: {p['depCount']}. A deployer has no runtime role during search. Each search head cluster needs its own deployer. A standalone ad-hoc search head does not need one.",
        f"License manager and monitoring console: {p['lmCount']} combined host. The ingest license is {gb(p['ingest'])} per day. The {sizing.indexers} indexers can accept about {n(sizing.rated_capacity, 0)} GB in a day before the {n(p['rate'], 0)} GB/day rating is exceeded on every peer.",
        f"Deployment servers: {p['dsCount']}, sized for a moderate number of forwarders. Several thousand universal forwarders means a larger deployment server.",
    ]


def change_rows(sizing):
    p = sizing.raw
    if p["ahMode"] == "single":
        adhoc = ["Ad-hoc search must survive a host failure", "Replace the single ad-hoc search head with a three-node cluster and a second deployer."]
    else:
        adhoc = ["Ad-hoc search is already clustered", "Keep that cluster separate from Enterprise Security, and keep a deployer for it."]
    return [
        ["Measured on-disk size is well above 50 percent of the original data", "Scale hot/warm and cold by the measured ratio. A move from 50 percent to 70 percent is about 1.4 times the online storage."],
        ["Detections well above ~60, or data-model acceleration lagging ingest", "Move indexers from the selected build toward 48 cores and 128 GB. Add an Enterprise Security search head if the skip rate is on the search head."],
        adhoc,
        [f"Investigators routinely search the full {p['hotDays'] + p['coldDays']} days", f"Buy the cold array at {n(p['iopsTarget'], 0)} IOPS per LUN rather than {n(p['iopsMin'], 0)}."],
        ["Frozen must thaw without rebuilding tsidx", f"Archive the whole bucket. Plan {tb(sizing.full_frozen_one, 0)} per copy instead of {tb(sizing.frozen_one, 0)}."] if not p["frozenTsidx"] else ["Frozen already includes tsidx", "The buy already uses the whole-bucket archive size."],
        ["A second data centre is required", "Redesign as a multi-site cluster. Do not stretch the Enterprise Security search head cluster across sites."],
        [f"Daily ingest grows past the all-up rating of {n(sizing.rated_capacity, 0)} GB/day", f"Add indexers. At {n(p['rate'], 0)} GB/day, each new indexer adds that much rated ingest, and the spare count still needs to cover the failure case of {n(sizing.failure_capacity, 0)} GB/day."],
    ]

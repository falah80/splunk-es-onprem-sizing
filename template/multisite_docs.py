"""Word and PowerPoint for inputs that come from the multi-site calculator page."""

from __future__ import annotations

from docx import Document
from docx.shared import Cm, Pt as DocPt, RGBColor as DocRGB
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches

from template.docx_template import INK, NAVY, TEAL, _bullet, _footer, _heading, _para, _table
from template.pptx_template import (
    P_NAVY, P_TEAL, P_WHITE, SLIDE_H, SLIDE_W, add_rect, add_text, fill_table, new_slide,
)
from template.text import PRODUCT, document_stamp, gb, long_datetime, n, tb


def build_multisite_docx(sizing, path):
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
        size=14, color="5C6B7A", after=2,
    )
    _para(doc, stamp, size=14, bold=True, color=NAVY, after=8)
    if p["customer"]:
        _para(doc, p["customer"], size=14, bold=True, color=NAVY, after=8)
    status = "Inputs satisfy the two-site design rules." if sizing.ready else "Review the failed checks before using these numbers."
    _para(doc, f"{stamp}. {status} Enterprise Security is not stretched across the two sites.", size=12, after=12)
    _table(doc, ["", ""], [
        ["Servers", str(sizing.servers)],
        ["Indexers", f"{sizing.n1} at site 1  ·  {sizing.n2} at site 2"],
        ["Enterprise Security", f"{p['es1']} at site 1  ·  {p['es2']} at site 2"],
        ["Cold SAN", f"{tb(sizing.san, 0)} usable, both sites"],
        ["Hot/warm NVMe", f"{tb(sizing.nvme_usable, 0)} usable, both sites"],
        ["Frozen", f"{sizing.raw['frozenCopies']} × {tb(sizing.frozen_one, 0)}"],
    ], [6.2, 11.2])
    doc.add_page_break()

    _heading(doc, "1.  Where the ingest sits")
    _para(doc, (
        f"Total ingest is {gb(p['ingest'])} per day. Site 1 originates {n(p['site1Share'] * 100, 0)} percent of it, "
        f"{n(sizing.site1_ingest, 0)} GB/day, and site 2 originates {n(sizing.site2_ingest, 0)} GB/day. "
        + ("Each site is sized to accept the full daily ingest if the other site is lost."
           if p["acceptAll"] else "Each site is sized only for the ingest that originates there.")
    ))
    _table(doc, ["Case", "Site 1", "Site 2"], [
        ["Indexers", str(sizing.n1), str(sizing.n2)],
        ["Normal ingest per indexer", f"{n(sizing.per_normal1, 0)} GB/day", f"{n(sizing.per_normal2, 0)} GB/day"],
        ["Other site down", f"{n(sizing.per_down1, 0)} GB/day", f"{n(sizing.per_down2, 0)} GB/day"],
        ["Design rate", f"{n(p['rate'], 0)} GB/day", f"{n(p['rate'], 0)} GB/day"],
    ], [5.8, 5.8, 5.8])

    _heading(doc, "2.  Copies")
    _para(doc, (
        f"The originating site keeps {sizing.raw_origin} raw copies and {sizing.search_origin} searchable copies. "
        f"The other site keeps {sizing.raw_other} raw copies and {sizing.search_other} searchable copies. "
        "Enterprise Security search heads stay in their own site. Do not stretch that cluster across sites."
    ))
    _table(doc, ["Tier", "Site 1", "Site 2", "Both"], [
        ["Online GB per retained day", f"{n(sizing.gb1, 0)} GB", f"{n(sizing.gb2, 0)} GB", f"{n(sizing.gb1 + sizing.gb2, 0)} GB"],
        ["Hot/warm, including summaries", tb(sizing.hot1, 1), tb(sizing.hot2, 1), tb(sizing.hot1 + sizing.hot2, 1)],
        ["Cold", tb(sizing.cold1, 1), tb(sizing.cold2, 1), tb(sizing.cold1 + sizing.cold2, 1)],
        ["Data-model summaries", tb(sizing.dma1, 1), tb(sizing.dma2, 1), tb(sizing.dma, 1)],
    ], [5.4, 3.8, 3.8, 4.4])

    _heading(doc, "3.  Storage to buy")
    _table(doc, ["Pool", "Site 1", "Site 2"], [
        ["Indexers", str(sizing.n1), str(sizing.n2)],
        ["NVMe, each indexer", f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB, RAID 10, {tb(sizing.raid_usable, 1)} usable", f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB, RAID 10, {tb(sizing.raid_usable, 1)} usable"],
        ["Cold LUN, each indexer", tb(sizing.lun1, 0), tb(sizing.lun2, 0)],
        ["Cold SAN", tb(sizing.san1, 0), tb(sizing.san2, 0)],
        ["Hot/warm required after failures", tb(sizing.hot_req1, 1), tb(sizing.hot_req2, 1)],
    ], [5.4, 5.9, 6.1])
    _bullet(doc, "Hot and warm buckets stay on local NVMe. Do not place them on NFS.")
    _bullet(doc, "Cold is a block LUN on each indexer, Fibre Channel or iSCSI. Each site has its own SAN.")
    _bullet(doc, f"Frozen is {tb(sizing.frozen_one, 0)} per copy, {tb(sizing.frozen_all, 0)} for {p['frozenCopies']} copies. Place the copies on separate systems, one in each site when two copies are kept. The replication factor does not multiply the archive.")

    _heading(doc, "4.  Servers")
    _table(doc, ["Role", "Site 1", "Site 2", "CPU", "RAM"], [
        ["Indexer", str(sizing.n1), str(sizing.n2), f"{p['idxCores']} cores ({sizing.vcpu} vCPU)", f"{p['idxRam']} GB"],
        ["Enterprise Security search head", str(p["es1"]), str(p["es2"]), f"{p['esCores']} cores ({p['esCores'] * 2} vCPU)", f"{p['esRam']} GB"],
        ["Ad-hoc search head", str(p["ah1"]), str(p["ah2"]), f"{p['ahCores']} cores", f"{p['ahRam']} GB"],
        ["Search head cluster deployer", "1" if p["es1"] >= 3 else "0", "1" if p["es2"] >= 3 else "0", f"{p['depCores']} cores", f"{p['depRam']} GB"],
        ["Cluster manager", str(p["cmCount"]), "One in each site", f"{p['cmCores']} cores", f"{p['cmRam']} GB"],
        ["License manager and monitoring console", str(p["lmCount"]), "Site 1", f"{p['lmCores']} cores", f"{p['lmRam']} GB"],
        ["Deployment server", str(p["dsCount"]), "One in each site", f"{p['dsCores']} cores", f"{p['dsRam']} GB"],
        ["All servers", str(sizing.servers), "", f"{sizing.cores} cores", f"{sizing.ram:,} GB"],
    ], [5.6, 2.6, 3.4, 3.2, 2.6])
    if not sizing.ready:
        _heading(doc, "5.  Checks")
        _table(doc, ["Check", "Result"], [[name, "Pass" if ok else detail] for name, ok, detail in sizing.checks], [8.0, 9.4])
    _para(doc, stamp, size=11, bold=True, color=NAVY, before=12)
    core = doc.core_properties
    core.title = PRODUCT
    core.subject = f"On-premises CMP sizing template for {gb(p['ingest'])} per day, {stamp}"
    core.category = "Sizing template"
    core.comments = f"Generated from the multi-site calculator. {stamp}. Splunk SOAR is not included."
    doc.save(path)


def build_multisite_pptx(sizing, path):
    p = sizing.raw
    stamp = document_stamp(p)
    footer = f"{PRODUCT}  ·  {stamp}"
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    prs.core_properties.title = PRODUCT
    prs.core_properties.subject = f"On-premises CMP sizing template for {gb(p['ingest'])} per day, {stamp}"
    prs.core_properties.category = "Sizing template"

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, P_NAVY)
    add_rect(slide, 0, 0, Inches(0.18), SLIDE_H, P_TEAL)
    add_text(slide, Inches(0.7), Inches(1.45), Inches(11.5), Inches(0.35), "ON-PREMISES SIZING TEMPLATE", size=14, bold=True, color=RGBColor(0x8F, 0xC9, 0xC3))
    add_text(slide, Inches(0.7), Inches(1.95), Inches(12), Inches(1.6), "Splunk Enterprise\nand Splunk Enterprise Security\nEditions CMP", size=32, bold=True, color=P_WHITE)
    add_text(slide, Inches(0.7), Inches(4.3), Inches(11.5), Inches(0.8), f"Enterprise {p['enterpriseVersion']}   ·   Enterprise Security {p['esVersion']}   ·   {gb(p['ingest'])} per day   ·   Linux\n{stamp}", size=16, color=RGBColor(0xC5, 0xD0, 0xDC))
    add_text(
        slide, Inches(0.7), Inches(5.4), Inches(11.5), Inches(1.2),
        f"{sizing.n1} indexers at site 1  ·  {sizing.n2} indexers at site 2  ·  {sizing.servers} servers\n"
        f"{tb(sizing.san, 0)} cold SAN  ·  {tb(sizing.nvme_usable, 0)} hot/warm NVMe  ·  {tb(sizing.frozen_all, 0)} frozen",
        size=16, color=P_WHITE,
    )

    slide = new_slide(prs, "Two sites", stamp, footer)
    fill_table(
        slide, Inches(0.48), Inches(1.35), Inches(12.35), Inches(4.6),
        ["", "Site 1", "Site 2"],
        [
            ["Ingest that originates here", f"{n(sizing.site1_ingest, 0)} GB/day", f"{n(sizing.site2_ingest, 0)} GB/day"],
            ["Indexers", str(sizing.n1), str(sizing.n2)],
            ["Normal ingest per indexer", f"{n(sizing.per_normal1, 0)} GB/day", f"{n(sizing.per_normal2, 0)} GB/day"],
            ["Other site down", f"{n(sizing.per_down1, 0)} GB/day", f"{n(sizing.per_down2, 0)} GB/day"],
            ["Hot/warm", tb(sizing.hot1, 1), tb(sizing.hot2, 1)],
            ["Cold", tb(sizing.cold1, 1), tb(sizing.cold2, 1)],
            ["Cold SAN to buy", tb(sizing.san1, 0), tb(sizing.san2, 0)],
            ["Enterprise Security search heads", str(p["es1"]), str(p["es2"])],
        ],
        [Inches(4.7), Inches(3.8), Inches(3.85)], font=15,
    )

    slide = new_slide(prs, "Servers and archive", f"{sizing.servers} Linux servers. {sizing.cores:,} cores. {sizing.ram:,} GB RAM. {stamp}", footer)
    fill_table(
        slide, Inches(0.48), Inches(1.4), Inches(12.35), Inches(4.8),
        ["Role", "Count", "Notes"],
        [
            ["Indexers", str(sizing.indexers), f"{sizing.n1} at site 1 and {sizing.n2} at site 2. {p['idxCores']} cores, {p['idxRam']} GB."],
            ["Enterprise Security", str(p["es1"] + p["es2"]), "Kept in its own site. Not stretched across the two sites."],
            ["Ad-hoc search heads", str(p["ah1"] + p["ah2"]), f"{p['ah1']} at site 1 and {p['ah2']} at site 2. Enterprise Security is not installed."],
            ["Deployers", str(sizing.deployers), "One deployer for each Enterprise Security cluster."],
            ["Frozen archive", tb(sizing.frozen_all, 0), f"{p['frozenCopies']} copies of {tb(sizing.frozen_one, 0)}. Not multiplied by the replication factor."],
        ],
        [Inches(3.2), Inches(2.2), Inches(6.95)], font=15,
    )
    total = len(prs.slides)
    for index, content in enumerate(prs.slides):
        if index == 0:
            continue
        add_text(content, Inches(11.4), Inches(7.22), Inches(1.5), Inches(0.28), f"{index + 1}  /  {total}", size=11, color=P_WHITE, align=PP_ALIGN.RIGHT)
    prs.save(path)

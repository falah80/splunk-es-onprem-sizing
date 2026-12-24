"""PowerPoint template for Splunk Enterprise and Enterprise Security Editions CMP."""

from __future__ import annotations

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from template.text import (
    PRODUCT, es_label, es_runs, frozen_phrase, gb, long_date, management_count, n, tb,
)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
P_NAVY = RGBColor(0x0F, 0x2C, 0x4C)
P_TEAL = RGBColor(0x0E, 0x6E, 0x6E)
P_INK = RGBColor(0x1F, 0x29, 0x37)
P_MUTED = RGBColor(0x5C, 0x6B, 0x7A)
P_WHITE = RGBColor(0xFF, 0xFF, 0xFF)
P_BG = RGBColor(0xF7, 0xF8, 0xFA)
P_ZEBRA = RGBColor(0xF4, 0xF7, 0xFA)


def _run(run, text, size, bold, color):
    run.text = text
    run.font.name = "Calibri"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_text(slide, left, top, width, height, text, size=16, bold=False, color=P_INK, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    shape = slide.shapes.add_textbox(left, top, width, height)
    frame = shape.text_frame
    frame.word_wrap = True
    frame.auto_size = None
    frame.margin_left = Inches(0.02)
    frame.margin_right = Inches(0.02)
    frame.margin_top = 0
    frame.margin_bottom = 0
    frame._txBody.bodyPr.set("anchor", {MSO_ANCHOR.TOP: "t", MSO_ANCHOR.MIDDLE: "ctr", MSO_ANCHOR.BOTTOM: "b"}.get(anchor, "t"))
    for index, line in enumerate(str(text).split("\n")):
        paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
        paragraph.alignment = align
        paragraph.space_after = Pt(0)
        paragraph.space_before = Pt(0)
        _run(paragraph.add_run(), line, size, bold, color)
    return shape


def add_rect(slide, left, top, width, height, fill):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    return shape


def add_round(slide, left, top, width, height, fill):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.fill.background()
    try:
        shape.adjustments[0] = 0.08
    except Exception:
        pass
    return shape


def new_slide(prs, title, subtitle, footer):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, P_BG)
    add_rect(slide, 0, 0, SLIDE_W, Inches(0.08), P_NAVY)
    add_text(slide, Inches(0.48), Inches(0.28), Inches(12.3), Inches(0.46), title, size=26, bold=True, color=P_NAVY)
    if subtitle:
        add_text(slide, Inches(0.48), Inches(0.74), Inches(12.3), Inches(0.36), subtitle, size=14, color=P_MUTED)
    add_rect(slide, 0, Inches(7.22), SLIDE_W, Inches(0.28), P_NAVY)
    add_text(slide, Inches(0.48), Inches(7.22), Inches(10.5), Inches(0.28), footer, size=11, color=P_WHITE, anchor=MSO_ANCHOR.MIDDLE)
    return slide


def set_cell(cell, text, size, bold, color):
    cell.text_frame.word_wrap = True
    paragraph = cell.text_frame.paragraphs[0]
    paragraph.alignment = PP_ALIGN.LEFT
    paragraph.clear()
    run = paragraph.add_run()
    run.text = str(text)
    run.font.name = "Calibri"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def fill_table(slide, left, top, width, height, headers, rows, widths, font=13):
    shape = slide.shapes.add_table(1 + len(rows), len(headers), left, top, width, height)
    table = shape.table
    for index, col_width in enumerate(widths):
        table.columns[index].width = col_width
    for index, header in enumerate(headers):
        set_cell(table.cell(0, index), header, font, True, P_WHITE)
    for row_index, row in enumerate(rows):
        for col_index, value in enumerate(row):
            set_cell(table.cell(row_index + 1, col_index), value, font, False, P_INK)
    for row_index, row in enumerate(table.rows):
        for cell in row.cells:
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = P_NAVY if row_index == 0 else (P_ZEBRA if row_index % 2 == 0 else P_WHITE)
            for paragraph in cell.text_frame.paragraphs:
                for run in paragraph.runs:
                    run.font.color.rgb = P_WHITE if row_index == 0 else P_INK
                    run.font.bold = row_index == 0
                    run.font.size = Pt(font)
                    run.font.name = "Calibri"
    return shape


def kpi(slide, left, top, width, height, value, label):
    add_round(slide, left, top, width, height, P_WHITE)
    add_rect(slide, left, top, Inches(0.08), height, P_TEAL)
    add_text(slide, left + Inches(0.22), top + Inches(0.12), width - Inches(0.32), Inches(0.48), value, size=22, bold=True, color=P_NAVY)
    add_text(slide, left + Inches(0.22), top + Inches(0.62), width - Inches(0.32), height - Inches(0.72), label, size=12, color=P_MUTED)


def build_pptx(sizing, path):
    p = sizing.raw
    prepared = long_date(p["prepared"])
    footer = f"{PRODUCT}  ·  {gb(p['ingest'])}/day  ·  {prepared}"
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    prs.core_properties.title = PRODUCT
    prs.core_properties.subject = f"On-premises CMP sizing template for {gb(p['ingest'])} per day"
    prs.core_properties.category = "Sizing template"

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_rect(slide, 0, 0, SLIDE_W, SLIDE_H, P_NAVY)
    add_rect(slide, 0, 0, Inches(0.18), SLIDE_H, P_TEAL)
    add_text(slide, Inches(0.7), Inches(1.35), Inches(11.5), Inches(0.35), "ON-PREMISES SIZING TEMPLATE", size=14, bold=True, color=RGBColor(0x8F, 0xC9, 0xC3))
    add_text(slide, Inches(0.7), Inches(1.85), Inches(12), Inches(1.7), "Splunk Enterprise\nand Splunk Enterprise Security\nEditions CMP", size=32, bold=True, color=P_WHITE)
    add_text(
        slide, Inches(0.7), Inches(4.15), Inches(11.5), Inches(0.4),
        f"Enterprise {p['enterpriseVersion']}   ·   Enterprise Security {p['esVersion']}   ·   {gb(p['ingest'])} per day   ·   single site   ·   Linux   ·   {prepared}",
        size=16, color=RGBColor(0xC5, 0xD0, 0xDC),
    )
    customer = (p["customer"] + "\n") if p["customer"] else ""
    add_text(
        slide, Inches(0.7), Inches(5.0), Inches(11.5), Inches(1.6),
        customer + (
            f"{sizing.indexers} {sizing.tier.lower()} indexers  ·  {es_label(sizing)}  ·  {p['ahCount']} ad-hoc search head"
            + ("s" if p["ahCount"] != 1 else "")
            + f"\n{tb(sizing.san, 0)} cold SAN  ·  {tb(sizing.nvme_usable, 0)} hot/warm NVMe  ·  {frozen_phrase(sizing)}"
        ),
        size=16, color=P_WHITE,
    )

    status = "Inputs satisfy the design rules." if sizing.ready else "Review the failed checks before ordering from these numbers."
    slide = new_slide(prs, "The design to buy", status, footer)
    cards = [
        (str(sizing.servers), "Linux servers"),
        (str(sizing.indexers), f"Indexers, {p['idxCores']} cores and {p['idxRam']} GB"),
        (str(p["esCount"] + p["ahCount"]), f"Search heads: {p['esCount']} for ES, {p['ahCount']} ad-hoc"),
        (tb(sizing.san, 0), f"Cold SAN, {sizing.indexers} × {tb(sizing.cold_lun, 0)} LUNs"),
        (tb(sizing.nvme_usable, 0), "Hot/warm NVMe, usable, RAID 10"),
        (tb(sizing.frozen_all, 0), f"Frozen archive, {p['frozenCopies']} × {tb(sizing.frozen_one, 0)}"),
    ]
    card_w, card_h = Inches(3.95), Inches(1.55)
    for index, (value, label) in enumerate(cards):
        kpi(
            slide,
            Inches(0.48) + (index % 3) * (card_w + Inches(0.18)),
            Inches(1.35) + (index // 3) * (card_h + Inches(0.18)),
            card_w, card_h, value, label,
        )
    add_text(
        slide, Inches(0.5), Inches(4.85), Inches(12.3), Inches(2.1),
        f"{sizing.base} indexers carry {gb(p['ingest'])} per day at the {n(p['rate'], 0)} GB/day rating. "
        f"{p['spares']} more are added so a {p['failures']}-peer failure still leaves every remaining indexer at {n(sizing.per_fail, 0)} GB/day.\n\n"
        "Hot and warm data stays on the indexer, on NVMe, in hardware RAID 10. Cold moves to a SAN LUN on each indexer. "
        "Frozen leaves the indexers entirely.\n\n" + es_runs(sizing),
        size=15, color=P_INK,
    )

    slide = new_slide(prs, "Requirements this sizing is built on", "", footer)
    frozen_kind = "raw journal and tsidx" if p["frozenTsidx"] else "raw journal"
    fill_table(
        slide, Inches(0.48), Inches(1.2), Inches(12.35), Inches(5.6),
        ["Input", "Value"],
        [
            ["Platform", f"Splunk Enterprise {p['enterpriseVersion']} and Enterprise Security {p['esVersion']}, Editions CMP"],
            ["Ingest", f"{gb(p['ingest'])}/day, rated at {n(p['rate'], 0)} GB/day per indexer"],
            ["Hot/warm", f"{p['hotDays']} days on local NVMe, hardware RAID 10"],
            ["Cold", f"{p['coldDays']} days on a SAN LUN per indexer. Online total is {p['hotDays'] + p['coldDays']} days."],
            ["Frozen", f"{p['frozenDays']} further days of the {frozen_kind}, {p['frozenCopies']} copies, off the indexers"],
            ["Cluster", f"Replication factor {p['rf']}, search factor {p['sf']}, single site"],
            ["Operating system", "64-bit Linux. The Enterprise Security search head cluster is Linux only."],
        ],
        [Inches(2.4), Inches(9.95)], font=15,
    )

    slide = new_slide(prs, "Where each tier sits", "C13 pattern: indexer cluster, dedicated Enterprise Security search tier, isolated ad-hoc search.", footer)
    columns = [
        (0.48, "Search", P_NAVY, [
            "Enterprise Security",
            es_label(sizing),
            f"{p['esCores']} cores ({p['esCores'] * 2} vCPU)",
            f"{p['esRam']} GB RAM",
            "",
            "Ad-hoc search",
            f"{p['ahCount']} search head" + ("s" if p["ahCount"] != 1 else ""),
            f"{p['ahCores']} cores, {p['ahRam']} GB",
            "ES is not installed",
        ]),
        (4.85, f"Indexers  ·  {sizing.indexers}", P_TEAL, [
            f"{p['idxCores']} cores, {p['idxRam']} GB each",
            f"Rated {n(p['rate'], 0)} GB/day",
            "",
            "Hot/warm on the server",
            f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB NVMe",
            f"RAID 10, {tb(sizing.raid_usable, 1)} usable",
            "",
            "Cold is not on the server",
        ]),
        (9.22, "External storage", P_NAVY, [
            "Cold SAN",
            f"{sizing.indexers} × {tb(sizing.cold_lun, 0)} LUNs",
            f"{tb(sizing.san, 0)} usable",
            "",
            "Frozen archive",
            frozen_phrase(sizing),
            "NAS or object storage",
            frozen_kind.capitalize(),
        ]),
    ]
    for x, title, color, lines in columns:
        add_round(slide, Inches(x), Inches(1.35), Inches(3.6), Inches(4.55), P_WHITE)
        add_rect(slide, Inches(x), Inches(1.35), Inches(3.6), Inches(0.5), color)
        add_text(slide, Inches(x + 0.15), Inches(1.42), Inches(3.3), Inches(0.4), title, size=16, bold=True, color=P_WHITE)
        add_text(slide, Inches(x + 0.18), Inches(2.0), Inches(3.25), Inches(3.7), "\n".join(lines), size=14, color=P_INK)
    add_text(
        slide, Inches(0.5), Inches(6.05), Inches(12.3), Inches(0.95),
        f"Management: {p['cmCount']} cluster managers, {p['depCount']} search head cluster deployer"
        + ("s" if p["depCount"] != 1 else "")
        + f", {p['lmCount']} license manager combined with the monitoring console, and {p['dsCount']} deployment server"
        + ("s" if p["dsCount"] != 1 else "")
        + ". Forwarders are out of this bill of materials. There is no intermediate forwarder tier and no SOAR cluster in this design.",
        size=13, color=P_MUTED,
    )

    slide = new_slide(
        prs,
        f"{sizing.indexers} indexers keep the failure case inside the rating",
        f"{sizing.base} peers would be enough at {n(p['rate'], 0)} GB/day. The extra {p['spares']} are the failure buffer.",
        footer,
    )
    peer_rows = [[f"{sizing.indexers}, normal operation", f"{n(sizing.per_up, 0)} GB/day", "Inside the rating" if sizing.per_up <= p["rate"] else "Above the rating"]]
    if sizing.indexers > 1:
        peer_rows.append([f"{sizing.indexers - 1}, one indexer down", f"{n(sizing.per_one, 0)} GB/day", "Inside the rating" if sizing.per_one <= p["rate"] else "Above the rating"])
    if p["failures"] not in (0, 1) and sizing.indexers > p["failures"]:
        peer_rows.append([
            f"{sizing.indexers - p['failures']}, {p['failures']} indexers down",
            f"{n(sizing.per_fail, 0)} GB/day",
            "Inside the rating" if sizing.per_fail <= p["rate"] else "Above the rating",
        ])
    fill_table(slide, Inches(0.48), Inches(1.3), Inches(12.35), Inches(2.3), ["Peers available", "Ingest per peer", "Result"], peer_rows, [Inches(4.1), Inches(3.3), Inches(4.95)], font=16)
    notes = [
        (f"{sizing.tier} CPU is the selected build.", f"{p['idxCores']} cores ({sizing.vcpu} vCPU) and {p['idxRam']} GB. Enterprise Security requires at least 32 GB. Move to 48 cores and 128 GB only if detections climb well past about 60, or if data-model acceleration falls behind."),
        (f"{n(p['rate'], 0)} GB/day is a ceiling.", "A large Enterprise Security test reached about 188 GB/day per indexer and already skipped 4.9 percent of searches. Do not plan production there."),
        ("Virtual machines.", f"Reserve the {p['idxCores']} cores and {p['idxRam']} GB. A virtual indexer ingests about 10 to 15 percent more slowly than bare metal."),
    ]
    for index, (heading, body) in enumerate(notes):
        x = Inches(0.48 + index * 4.2)
        add_round(slide, x, Inches(4.0), Inches(4.02), Inches(2.9), P_WHITE)
        add_text(slide, x + Inches(0.18), Inches(4.15), Inches(3.66), Inches(0.7), heading, size=15, bold=True, color=P_NAVY)
        add_text(slide, x + Inches(0.18), Inches(4.85), Inches(3.66), Inches(1.85), body, size=13, color=P_INK)

    slide = new_slide(prs, "How the terabytes were calculated", "Raw journal is kept for every replication copy. Tsidx is kept for every searchable copy.", footer)
    add_round(slide, Inches(0.48), Inches(1.25), Inches(12.35), Inches(1.05), P_NAVY)
    add_text(
        slide, Inches(0.7), Inches(1.4), Inches(12.0), Inches(0.75),
        f"{n(p['ingest'], 0)} GB  ×  ({n(p['rawPct'], 0)}% × {p['rf']}  +  {n(p['tsidxPct'], 0)}% × {p['sf']})  =  {n(sizing.gb_per_day, 0)} GB for every day kept online",
        size=20, bold=True, color=P_WHITE, anchor=MSO_ANCHOR.MIDDLE,
    )
    fill_table(
        slide, Inches(0.48), Inches(2.55), Inches(12.35), Inches(4.2),
        ["Tier", "Days", "Data", "Notes"],
        [
            ["Hot/warm index", str(p["hotDays"]), tb(sizing.hot_index, 1), f"{n(p['rawPct'], 0)}% raw × RF {p['rf']}, plus {n(p['tsidxPct'], 0)}% tsidx × SF {p['sf']}"],
            ["Data-model summaries", f"up to {p['dmaDays']} days", tb(sizing.dma, 1), "Documented factor, times the search factor when that switch is on"],
            ["Hot/warm total", str(p["hotDays"]), tb(sizing.hot_total, 1), "Lives on the NVMe RAID 10 volume"],
            ["Cold", str(p["coldDays"]), tb(sizing.cold, 1), "Same ratio. Searchable. On the SAN."],
            ["Frozen, each copy", str(p["frozenDays"]), tb(sizing.frozen_data, 1), f"Buy {tb(sizing.frozen_one, 0)} per copy."],
        ],
        [Inches(3.15), Inches(2.1), Inches(1.7), Inches(5.4)], font=14,
    )

    slide = new_slide(
        prs, "Storage to purchase",
        f"Per-indexer disks were sized for {sizing.survivors} survivors of {sizing.sizing_peers} peers, near {n(p['fillPct'], 0)}% full.",
        footer,
    )
    fill_table(
        slide, Inches(0.48), Inches(1.3), Inches(12.35), Inches(3.4),
        ["Pool", "Per indexer", "Cluster buy"],
        [
            ["Hot/warm NVMe, RAID 10", f"{p['nvmeCount']}× {n(p['nvmeTb'], 2)} TB  →  {tb(sizing.raid_usable, 1)} usable", f"{sizing.nvme_drives} drives, {tb(sizing.nvme_raw, 0)} raw, {tb(sizing.nvme_usable, 0)} usable"],
            ["Cold SAN LUN", f"{tb(sizing.cold_lun, 0)} block LUN", f"{sizing.indexers} LUNs, {tb(sizing.san, 0)} usable"],
            ["Frozen archive", "Not on the indexer", f"{p['frozenCopies']} × {tb(sizing.frozen_one, 0)}, separate systems"],
            ["Indexer OS", "2× 480 GB SSD, RAID 1", f"{sizing.indexers * 2} drives, separate from index data"],
        ],
        [Inches(3.5), Inches(4.35), Inches(4.5)], font=14,
    )
    add_text(
        slide, Inches(0.5), Inches(5.0), Inches(12.3), Inches(1.9),
        f"Steady state on {sizing.indexers} indexers fills about {tb(sizing.steady_hot, 0)} of each {tb(sizing.raid_usable, 1)} RAID 10 volume and about {tb(sizing.steady_cold, 0)} of each {tb(sizing.cold_lun, 0)} LUN. "
        f"With {p['failures']} peers down, survivors hold about {tb(sizing.fail_hot, 0)} and {tb(sizing.fail_cold, 0)}.\n\n"
        f"Cold IOPS: at least {n(p['iopsMin'], 0)} per LUN ({n(sizing.indexers * p['iopsMin'], 0)} on the array). "
        f"Use {n(p['iopsTarget'], 0)} per LUN ({n(sizing.indexers * p['iopsTarget'], 0)} on the array) if search past {p['hotDays']} days is routine.",
        size=14, color=P_INK,
    )

    slide = new_slide(prs, "Server bill of materials", f"{sizing.servers} Linux servers. Every Splunk host needs AVX, SSE4.2, and AES-NI.", footer)
    fill_table(
        slide, Inches(0.4), Inches(1.15), Inches(12.55), Inches(5.7),
        ["Role", "Qty", "CPU", "RAM", "Local disk"],
        [
            ["Indexer", str(sizing.indexers), f"{p['idxCores']} cores ({sizing.vcpu} vCPU)", f"{p['idxRam']} GB", f"RAID 1 OS pair, RAID 10 NVMe, {tb(sizing.cold_lun, 0)} SAN LUN"],
            ["Enterprise Security search head", str(p["esCount"]), f"{p['esCores']} cores ({p['esCores'] * 2} vCPU)", f"{p['esRam']} GB", "200 GB SSD + 1 TB NVMe"],
            ["Ad-hoc search head", str(p["ahCount"]), f"{p['ahCores']} cores ({p['ahCores'] * 2} vCPU)", f"{p['ahRam']} GB", "1 TB NVMe, ES not installed"],
            ["Cluster manager", str(p["cmCount"]), f"{p['cmCores']} cores", f"{p['cmRam']} GB", "500 GB SSD"],
            ["Search head cluster deployer", str(p["depCount"]), f"{p['depCores']} cores", f"{p['depRam']} GB", "500 GB SSD"],
            ["License manager + monitoring console", str(p["lmCount"]), f"{p['lmCores']} cores", f"{p['lmRam']} GB", "1 TB SSD"],
            ["Deployment server", str(p["dsCount"]), f"{p['dsCores']} cores", f"{p['dsRam']} GB", "500 GB SSD"],
        ],
        [Inches(3.7), Inches(0.8), Inches(2.35), Inches(1.15), Inches(4.55)], font=12,
    )

    slide = new_slide(prs, "Compute, and why search is split", "", footer)
    mgmt_cores = p["cmCount"] * p["cmCores"] + p["depCount"] * p["depCores"] + p["lmCount"] * p["lmCores"] + p["dsCount"] * p["dsCores"]
    mgmt_ram = p["cmCount"] * p["cmRam"] + p["depCount"] * p["depRam"] + p["lmCount"] * p["lmRam"] + p["dsCount"] * p["dsRam"]
    fill_table(
        slide, Inches(0.48), Inches(1.2), Inches(6.3), Inches(3.3),
        ["Group", "Cores", "RAM"],
        [
            [f"{sizing.indexers} indexers", n(sizing.indexers * p["idxCores"], 0), f"{n(sizing.indexers * p['idxRam'], 0)} GB"],
            [es_label(sizing), n(p["esCount"] * p["esCores"], 0), f"{n(p['esCount'] * p['esRam'], 0)} GB"],
            [f"{p['ahCount']} ad-hoc search head" + ("s" if p["ahCount"] != 1 else ""), n(p["ahCount"] * p["ahCores"], 0), f"{n(p['ahCount'] * p['ahRam'], 0)} GB"],
            [f"{management_count(sizing)} management servers", n(mgmt_cores, 0), f"{n(mgmt_ram, 0)} GB"],
            [f"{sizing.servers} servers", n(sizing.cores, 0), f"{n(sizing.ram, 0)} GB"],
        ],
        [Inches(3.1), Inches(1.4), Inches(1.8)], font=14,
    )
    add_round(slide, Inches(7.05), Inches(1.2), Inches(5.8), Inches(5.55), P_WHITE)
    add_text(slide, Inches(7.28), Inches(1.38), Inches(5.4), Inches(0.4), "Search tier", size=16, bold=True, color=P_NAVY)
    ah_note = (
        "The ad-hoc search head is one server, so ad-hoc search stops if that host stops. "
        "If that search has to survive a failure, make it a three-node cluster with its own deployer."
        if p["ahMode"] == "single"
        else f"Ad-hoc search is already a {p['ahCount']}-node cluster. Keep its deployer separate from Enterprise Security."
    )
    add_text(
        slide, Inches(7.28), Inches(1.9), Inches(5.35), Inches(4.6),
        "The validated architecture puts Enterprise Security on its own search tier. "
        "Only CIM-compatible add-ons, or apps built to work with Enterprise Security, go on those nodes.\n\n"
        "The other search tier is the isolation the architecture allows for everything else: ad-hoc search, reports, and non-security apps.\n\n"
        + ah_note + "\n\nDo not add ad-hoc nodes to the Enterprise Security cluster.",
        size=13, color=P_INK,
    )

    slide = new_slide(prs, "Network and platform rules", "", footer)
    items = [
        ("Dual 10 GbE", f"On every indexer and every search head. Average ingest is about {n(sizing.mbps, 0)} Mbps. The bandwidth is for replication and for rebuilding a peer."),
        ("Latency", "Under 100 ms between indexers. Under 200 ms between search head cluster members. Recovery time grows sharply past those points."),
        ("Hot/warm RAID 10", "Local NVMe only. A single drive failure must not eject the indexer. Do not put hot or warm buckets on NFS."),
        ("Cold on SAN", "One block LUN per indexer, Fibre Channel or iSCSI. NFS is supported and is slower to search."),
        ("Frozen off-box", "The replication factor does not apply to the archive. Keep each copy on its own system."),
        ("Instructions and OS", "Linux, with AVX, SSE4.2, and AES-NI. Reserve CPU and RAM if the hosts are virtual."),
    ]
    for index, (heading, body) in enumerate(items):
        x = Inches(0.48 + (index % 2) * 6.4)
        y = Inches(1.25 + (index // 2) * 1.85)
        add_round(slide, x, y, Inches(6.2), Inches(1.7), P_WHITE)
        add_text(slide, x + Inches(0.2), y + Inches(0.12), Inches(5.8), Inches(0.38), heading, size=16, bold=True, color=P_NAVY)
        add_text(slide, x + Inches(0.2), y + Inches(0.52), Inches(5.8), Inches(1.05), body, size=13, color=P_INK)

    slide = new_slide(prs, "Assumptions, and what would change the buy", "", footer)
    adhoc_change = (
        ["Ad-hoc search must survive a host failure", "Replace the one search head with a 3-node cluster and a second deployer."]
        if p["ahMode"] == "single"
        else ["Ad-hoc search is already clustered", "Keep it off the Enterprise Security cluster, with its own deployer."]
    )
    frozen_change = (
        ["Frozen must thaw without a tsidx rebuild", f"Archive the whole bucket: about {tb(sizing.full_frozen_one, 0)} per copy, not {tb(sizing.frozen_one, 0)}."]
        if not p["frozenTsidx"]
        else ["Frozen already includes tsidx", "The buy already uses the whole-bucket archive size."]
    )
    fill_table(
        slide, Inches(0.4), Inches(1.18), Inches(12.55), Inches(5.7),
        ["If this is true", "Change this"],
        [
            ["On-disk size is well above the 50% planning ratio", "Scale hot/warm and cold. 70% instead of 50% is about 1.4× online storage."],
            ["Detections move well past ~60, or summaries lag", "Indexers move to 48 cores and 128 GB."],
            adhoc_change,
            [f"Search past {p['hotDays']} days is routine", f"Cold array at {n(p['iopsTarget'], 0)} IOPS per LUN, not {n(p['iopsMin'], 0)}."],
            frozen_change,
            ["A second data centre is required", "Redesign as multi-site. Do not stretch the ES search head cluster."],
            [f"Ingest grows past {n(sizing.rated_capacity, 0)} GB/day", f"Add indexers. Keep the failure case inside {n(sizing.failure_capacity, 0)} GB/day."],
        ],
        [Inches(5.7), Inches(6.85)], font=13,
    )

    slide = new_slide(prs, "Before the order", "This is a planning estimate from the calculator and published Splunk ratios, not a Professional Services sizing.", footer)
    points = [
        ("1", "Confirm with Splunk", "Enterprise Security at 1 TB/day is the point at which Splunk asks for a Professional Services review. Take this bill of materials into that review."),
        ("2", "Measure the data", f"Index a sample for 30 days. If one searchable copy is far from {n(p['rawPct'] + p['tsidxPct'], 0)} percent of the original size, scale the SAN and the NVMe before the arrays are final."),
        ("3", "Hold the failure case", f"Do not drop the spare indexers, and do not shrink the {tb(sizing.raid_usable, 1)} and {tb(sizing.cold_lun, 0)} volumes, unless the failure requirement itself changes."),
    ]
    for index, (number, heading, body) in enumerate(points):
        y = Inches(1.3 + index * 1.8)
        add_round(slide, Inches(0.48), y, Inches(12.35), Inches(1.65), P_WHITE)
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.7), y + Inches(0.48), Inches(0.62), Inches(0.62))
        circle.fill.solid()
        circle.fill.fore_color.rgb = P_NAVY
        circle.line.fill.background()
        add_text(slide, Inches(0.7), y + Inches(0.58), Inches(0.62), Inches(0.42), number, size=18, bold=True, color=P_WHITE, align=PP_ALIGN.CENTER)
        add_text(slide, Inches(1.6), y + Inches(0.22), Inches(10.8), Inches(0.4), heading, size=18, bold=True, color=P_NAVY)
        add_text(slide, Inches(1.6), y + Inches(0.68), Inches(10.8), Inches(0.75), body, size=15, color=P_INK)

    total = len(prs.slides)
    for index, slide in enumerate(prs.slides):
        if index == 0:
            continue
        add_text(slide, Inches(11.4), Inches(7.22), Inches(1.5), Inches(0.28), f"{index + 1}  /  {total}", size=11, color=P_WHITE, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
    prs.save(path)

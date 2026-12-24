# Sizing template agent

This agent turns the online calculator into the Word and PowerPoint template for Splunk Enterprise and Splunk Enterprise Security Editions CMP. One command covers both calculator pages. The JSON `site` field selects the template: `single-site` or `multi-site`.

## When to run

Run this when someone asks for the CMP sizing document, the Word template, or the PowerPoint template, and they have inputs from the online calculator. Use the multi-site template when the inputs come from the multi-site page, or when the request is for a two-site design.

## What to do

1. Take the JSON file from **Download document inputs** on the calculator page. Its name is `Splunk-Enterprise-and-ES-Editions-CMP-single-site-YYYY-MM-DD-HHMM.json` or `Splunk-Enterprise-and-ES-Editions-CMP-multi-site-YYYY-MM-DD-HHMM.json`. The file is the only source of numbers. Do not retype the design from memory.
2. Optional cover fields, added to that JSON before generation, are `customer` (plain name, 80 characters or fewer) and `prepared` (`YYYY-MM-DD`). Leave them out when they were not supplied.
3. From the repository root, run:

```bash
python3 template/generate.py --input path/to/splunk-es-cmp-inputs.json --out-dir .
```

The checked-in examples are `template/sample-input.json` (single-site) and `template/sample-input-multisite.json` (multi-site).

4. The command writes two files. The names append the page and the time the documents were generated:

- `Splunk-Enterprise-and-ES-Editions-CMP-single-site-YYYY-MM-DD-HHMM.docx`
- `Splunk-Enterprise-and-ES-Editions-CMP-single-site-YYYY-MM-DD-HHMM.pptx`

A file from the multi-site page uses `multi-site` in that same position. The cover, the footer, and the last line of the Word document repeat that site name and the same date and time. Do not rename the files. Replace any older multi-site Word or PowerPoint output with this pair. Do not leave a shorter multi-site summary beside it.

5. Read the first line of the command output. If it says `Review`, list the failed checks and do not describe the pack as ready to order. If it says `Ready`, the inputs match the design rules.
6. Give the user the two files. The Word document is the full template. The PowerPoint document is the same design as slides.

## Multi-site template

`template/multisite_docs.py` is the two-site template. It follows the single-site section order, with site placement instead of one cluster. Word has 13 sections: recommendation, requirements, architecture, indexers and site loss, storage calculation, why each disk is larger than an even share, storage to buy, server bill of materials by site, search tier, management, network, assumptions, what would change, and references. PowerPoint has 12 slides in that same order.

Keep these rules in the generated text:

- One multisite indexer cluster. The originating site and the other site get the raw and searchable copies from the calculator.
- Enterprise Security stays inside one site. Do not stretch that search head cluster. A second site’s Enterprise Security search heads are a warm standby, not a second active cluster.
- Each site has its own cold SAN. Frozen is archived once and then replicated. Do not let both sites archive the same bucket.
- A site loss does not double the surviving site’s disk. Disk headroom is for indexer failures inside the site.
- Search heads and forwarders use site affinity.
- Linux, and no Splunk SOAR. SOAR is a separate set of servers.

## What this agent does not change

The generator owns the formulas, the checks, and the document wording. Do not edit the generated documents by hand to force a different server count or a different storage total. Change the calculator inputs and run the command again.

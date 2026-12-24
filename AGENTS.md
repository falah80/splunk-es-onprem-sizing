# Sizing template agent

This agent turns the online calculator into the standard Word and PowerPoint template for Splunk Enterprise and Splunk Enterprise Security Editions CMP.

## When to run

Run this when someone asks for the CMP sizing document, the Word template, or the PowerPoint template, and they have inputs from the online calculator.

## What to do

1. Take the JSON file from **Download document inputs** on the calculator page. The file is the only source of numbers. Do not retype the design from memory.
2. Optional cover fields, added to that JSON before generation, are `customer` (plain name, 80 characters or fewer) and `prepared` (`YYYY-MM-DD`). Leave them out when they were not supplied.
3. From the repository root, run:

```bash
python3 template/generate.py --input path/to/splunk-es-cmp-inputs.json --out-dir .
```

4. The command writes two files. The names append the page and the time the documents were generated:

- `Splunk-Enterprise-and-ES-Editions-CMP-single-site-YYYY-MM-DD-HHMM.docx`
- `Splunk-Enterprise-and-ES-Editions-CMP-single-site-YYYY-MM-DD-HHMM.pptx`

A file from the multi-site page uses `multi-site` in that same position. The cover, the footer, and the last line of the Word document repeat that site name and the same date and time. Do not rename the files.

5. Read the first line of the command output. If it says `Review`, list the failed checks and do not describe the pack as ready to order. If it says `Ready`, the inputs match the design rules.
6. Give the user the two files. The Word document is the full template. The PowerPoint document is the same design as slides.

## What this agent does not change

The generator owns the formulas, the checks, and the document wording. Do not edit the generated documents by hand to force a different server count or a different storage total. Change the calculator inputs and run the command again.

Single site, Linux, and no Splunk SOAR stay part of the template. A second site or SOAR is a different design.

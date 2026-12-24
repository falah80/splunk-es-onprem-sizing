# Splunk Enterprise Security on-premises sizing

Planning pack for Splunk Enterprise 10.5 with Enterprise Security 8.8 at 1,000 GB/day, single site, Linux.

| File | What it is |
| --- | --- |
| [Splunk-ES-10.5-Sizing-Recommendation.docx](Splunk-ES-10.5-Sizing-Recommendation.docx) | Full recommendation |
| [Splunk-ES-10.5-Sizing-Recommendation.pptx](Splunk-ES-10.5-Sizing-Recommendation.pptx) | Slide summary |
| [Splunk-ES-Sizing-Calculator-Single-site v2.1.xlsx](Splunk-ES-Sizing-Calculator-Single-site%20v2.1.xlsx) | Offline single-site calculator, version 2.1. Yellow cells are inputs. It includes the NVMe size list, the three indexer builds, and single-instance or clustered search heads. |
| [Splunk-ES-Sizing-Calculator-Multi-site v2.1.xlsx](Splunk-ES-Sizing-Calculator-Multi-site%20v2.1.xlsx) | Offline two-site calculator, version 2.1. Indexer cores and RAM use the same reference builds and note as the single-site workbook. |
| [Browser calculator](https://falah80.github.io/splunk-es-onprem-sizing/) | The same calculator as a web page. Yellow fields show the workbook notes, and the page can download a PDF, an Excel snapshot, or the JSON inputs for the document template. |
| [multi-site](https://falah80.github.io/splunk-es-onprem-sizing/multi-site/) | Two-site version of the same page. Defaults are 7 indexers per site, Enterprise Security at site 1 only, and 25 servers. |
| [Splunk-Enterprise-and-ES-Editions-CMP.docx](Splunk-Enterprise-and-ES-Editions-CMP.docx) | Standard Word template, filled from the calculator. The sample uses the 1,000 GB/day design. |
| [Splunk-Enterprise-and-ES-Editions-CMP.pptx](Splunk-Enterprise-and-ES-Editions-CMP.pptx) | The same template as slides. |

To fill the template from the current calculator page, download **Document inputs**, then run:

```bash
python3 template/generate.py --input path/to/splunk-es-cmp-inputs.json --out-dir .
```

The multi-site page uses the same command. Its checked-in example is `template/sample-input-multisite.json`. That template is the two-site recommendation: 13 Word sections and 12 slides, with Enterprise Security kept in site 1.

`AGENTS.md` is the procedure an agent follows for that command. The generator writes the Word and PowerPoint files with the page name and the time appended, for example `Splunk-Enterprise-and-ES-Editions-CMP-single-site-2026-12-24-1605.docx`. The multi-site page uses `multi-site` in that name.

The calculator opens on the same design as the documents: 9 mid-range indexers, cold data on SAN, frozen archive off the indexers, a 3-node Enterprise Security search head cluster at 16 physical cores (32 vCPU) and 128 GB each, and one ad-hoc search head.

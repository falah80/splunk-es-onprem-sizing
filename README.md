# Splunk Enterprise Security on-premises sizing

Planning pack for Splunk Enterprise 10.5 with Enterprise Security 8.8 at 1,000 GB/day, single site, Linux.

| File | What it is |
| --- | --- |
| [Splunk-ES-10.5-Sizing-Recommendation.docx](Splunk-ES-10.5-Sizing-Recommendation.docx) | Full recommendation |
| [Splunk-ES-10.5-Sizing-Recommendation.pptx](Splunk-ES-10.5-Sizing-Recommendation.pptx) | Slide summary |
| [Splunk-ES-Sizing-Calculator.xlsx](Splunk-ES-Sizing-Calculator.xlsx) | Offline calculator, version 2. Yellow cells are inputs. It includes the NVMe size list, the three indexer builds, and single-instance or clustered search heads. |
| [Browser calculator](https://falah80.github.io/splunk-es-onprem-sizing/) | The same calculator as a web page. Yellow fields show the workbook notes, and the page can download a PDF or an Excel snapshot. |

The calculator opens on the same design as the documents: 9 mid-range indexers, cold data on SAN, frozen archive off the indexers, a 3-node Enterprise Security search head cluster at 16 physical cores (32 vCPU) and 128 GB each, and one ad-hoc search head.

# Cyber-sanctioned companies: a census across the US, UK, EU and Australian programmes

**OSINT // TLP:CLEAR · DATASET**

| | |
|---|---|
| **Version** | 1.0 |
| **Author** | Belinda Álvarez, PhD · Independent researcher |
| **Data cut-off** | 04/10/2026 |
| **Companion to** | ENB-INV-2026-001, *Cyber-sanctioned companies* |
| **Licence** | CC BY 4.0, with the exceptions in [`LICENSE.md`](LICENSE.md) |
| **Corrections** | belinda.alvarez.research@protonmail.com |

The census records every company designated under the cyber-sanctions programmes of the United States, the United Kingdom, the European Union and Australia, from the start of each programme to 04/10/2026. It also records the government actions concerning those companies or their groups, most of the individuals those actions act on or name, by code only, and the companies’ links to other legal persons and entities.

An entity counts as a company where a government entry gives it a street address, a legal form or a registration number. State bodies, military units, armed groups, sole proprietorships and groups with no corporate form are left out (report, section 2.1). Nineteen US cyber-programme entity entries meet none of the three tests. They are on a sheet of their own and in no count of companies.

## Files

| File | What it holds |
|---|---|
| [`data/cyber-sanctioned-companies-v1.0.xlsx`](data/cyber-sanctioned-companies-v1.0.xlsx) | The dataset as one workbook of nine sheets |
| [`data/csv/`](data/csv/) | The same nine sheets, one CSV file each |
| [`data/cyber-sanctioned-companies-v1.0-identifiers.csv`](data/cyber-sanctioned-companies-v1.0-identifiers.csv) | 387 identifiers for use as research pivots, one to a row |
| [`LICENSE.md`](LICENSE.md) | The licence, its exceptions and the attributions |

## Sheets

| Sheet | What a row is | Rows |
|---|---|---|
| `readme` | The definition of a column or a convention. Read this sheet first | 93 |
| `companies` | A company of the census (C-001 to C-143, with seven numbers not used) | 136 |
| `outside` | A US cyber-programme entity entry that meets none of the three tests of a company | 19 |
| `events` | A government action: a designation, delisting, indictment, criminal complaint or seizure | 159 |
| `persons` | An individual, by person code | 221 |
| `links` | A tie between a company and another legal person or entity | 76 |
| `frame` | A US action from which the census starts | 78 |
| `lists` | A cyber programme or a government’s list | 8 |
| `sources` | A dated version of a government’s list | 8 |

## Linking the sheets

- **By id.** The `persons`, `links` and `frame` sheets and the identifier file give the ids of the companies that their rows concern and, where it applies, those of events, of links and of entities of the `outside` sheet.
- **By name.** The `companies_named` column of the `events` sheet gives companies by name, in the form of the document cited, and not by id. The row’s `summary` gives the `company_id` of most of them.
- **Type and group.** The `companies` sheet has no column for either. The type and group of each company, as in Annex A of the report, are in [`annex-a-types-and-groups.csv`](../scripts/annex-a-types-and-groups.csv), by `company_id`.

## Sources

Every value comes from a cited primary document or record: list entries, notices, releases and legal acts of the four governments, court and law-enforcement releases, company registers, regulators’ records, the RIPE Database, the RIPE NCC’s statistics and routing data (RIPEstat), and domain registration records. Three kinds of value come from OpenSanctions, a compiler of sanctions data: its programme codes, links to its pages and its figures by country for each programme’s companies. News reports and vendor reports are not cited.

Only what a register provides free of charge and without a log-in or electronic identification is used. A document named in a row’s text may be linked from another row, or not at all.

## Individuals

Individuals appear as person codes (P-001, P-002 and so on). No name, alias, online handle, date or place of birth, identity number, city of residence or family relationship is recorded. A name that forms part of an e-mail address, a URL or a company’s registered name is kept as the source writes it.

Twelve individuals counted on the `events` sheet have no code and no row (`readme` sheet, “individuals”).

The codes are pseudonyms, not anonymisation. An individual can be identified from the public documents cited, and the data remain personal data. Anyone who reuses them is responsible for doing so lawfully.

## Using the files

The CSV files are UTF-8 and comma-separated, with one header row. Dates in date columns are yyyy-mm-dd. Dates in text are dd/mm/yyyy, except in quotations and in `date_established_as_printed`, which keeps the source’s form. Import every column as text: opened directly, a spreadsheet program can drop the leading zeros of registration numbers and convert dates.

An empty cell means that the value is not known or does not apply. An empty `date_delisted` does not confirm that a company is still listed.

Domains, URLs and e-mail addresses that a designated actor controls are defanged. So are IP addresses and the three domains of the identifier file that come from the RIPE Database and domain registration records. The `readme` sheet gives the exceptions (“conventions”). To restore a value, replace `[.]` with `.`, `[:]` with `:`, `hxxps` with `https` and `hxxp` with `http`. Links to governments, registers, the RIPE NCC’s services, domain registration records, the Internet Archive and OpenSanctions are live.

## Identifier file

`data/cyber-sanctioned-companies-v1.0-identifiers.csv` lists 387 identifiers of ten types: domains, URLs, registration numbers, IPv4 and IPv6 blocks, autonomous system numbers, RIPE Database organisation, maintainer and role handles, and the actor, operation and malware names that government documents tie to companies of the census or entities of the `outside` sheet. Each row gives the company, entity or link it concerns, the type, the value, a description, the page and day on which it was read and, where needed, a note. Telephone numbers, e-mail addresses and RIPE Database handles of persons are not included.

The file is a set of research pivots, not a block-list. Its values are as the sources gave them on the days read. Annex C.4 of the report says which were checked for current use. Part of the address space in the file carried, on 27/10/2026, the organisation of NetCrafters OÜ, which no government document in the dataset names. A domain or block may since have passed to an unrelated holder.

## Limits

- The US has designated 132 of the 136 companies, so the census rests mostly on US documents and shows US priorities most clearly.
- Company registers were read for the 19 companies registered or holding a registered branch in the EU, EEA, UK and Serbian registers, and for none of the other 117.
- Findings and charges are recorded as the governments state them. The dataset does not test them and makes no finding of wrongdoing.
- Listing status is that of the later dated version of each list on the `sources` sheet, with the exceptions that the `readme` sheet gives. Later changes are not recorded.
- The rows carry no source grades. The grading key is in Table D.2 of the report.

## Citation

Belinda Álvarez (2026), Cyber-sanctioned companies: a census across the US, UK, EU and Australian programmes, version 1.0. https://github.com/belindaalvarez/cyber-sanctioned-companies-report/tree/main/dataset

Cite the version used.

## Corrections

A correction to any row can be requested by e-mail to belinda.alvarez.research@protonmail.com, giving the sheet and the row’s id. Corrections are made in a new version and recorded in [`CHANGELOG.md`](../CHANGELOG.md).

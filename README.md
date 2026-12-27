# Cyber-sanctioned companies

*The 136 companies designated under US, UK, EU and Australian cyber-sanctions programmes, 2016–2026. An open-source investigation into the corporate ties of state and criminal threat actors.*

**OSINT // TLP:CLEAR**

| | |
|---|---|
| **Document ID** | ENB-INV-2026-001 · version 1.0 · 27/12/2026 |
| **Author** | Belinda Álvarez, PhD · Independent researcher |
| **Data cut-off** | 04/10/2026 |
| **Read** | [Executive Brief](ENB-INV-2026-001-Executive-Brief-v1.0.pdf) (two pages) · [Report](ENB-INV-2026-001-v1.0.pdf) (11 chapters, five annexes) · [Dataset](dataset/) (136 companies, 159 events, 387 identifiers) |
| **Corrections** | belinda.alvarez.research@protonmail.com |

## About this investigation

The investigation rests on a census of the 136 companies that the United States, the United Kingdom, the European Union and Australia designated under their cyber-sanctions programmes from 2016 to 04/10/2026. The 136 include state-linked contractors, hosting providers, crypto exchanges and companies tied to scam compounds.

Cyber sanctions name companies that governments tie to threat actors and operations, for example Wuhan Xiaoruizhi to APT31, Sichuan Juxinhe to Salt Typhoon, Chosun Expo to Lazarus Group and the Garantex crypto exchange to LockBit ransomware. A sanctions list entry, however, is one government’s record of one company. It does not show whether the company still exists, whether a new company carries on its business or whether other governments designate it. The report finds cases of each among the 136 companies. An actor profile or a sanctions screen based on the entry alone can therefore present an ended company as current, leave out the new company or overlook another government’s designation. The report shows how far company registers, RIPE Database records and the other governments’ lists can fill these gaps.

For all 136 companies the report checks the four governments’ lists against the designation and charge documents and against one another. For the 19 companies registered or holding a registered branch in the EU, EEA, UK and Serbian company registers, it also checks the lists against those registers. The case study follows the address space of one designated hosting provider, Aeza Group, in the RIPE NCC’s registry and routing records.

The report does not itself attribute any cyber operation to a state or threat actor and makes no finding of wrongdoing against any company or individual.

## Five key judgements

**KJ-A. New companies after designation.** The report assesses that, in three groups of related companies, a designated company’s business carried on after its designation through four new companies. The US listed the new companies 139 to 552 days after their registration or establishment, and neither the UK, the EU nor Australia had listed them before. The four are Quantlog Oy (removed from the SDN List on 13/03/2026 without a stated reason), of the Finnish Optima Freight companies; Hypercore Ltd and Datavice MCHJ, of Aeza Group; and Grinex, of the Garantex crypto exchange. All but Grinex were registered or established two days after the US first designated companies of their group. After the US designated Aeza Group LLC on 01/07/2025, an address object in the RIPE Database created as AezaNet was renamed HYPERCORE-NL. The renaming, 40 days before the US listed Hypercore Ltd, links Aeza Group’s address space to the Hypercore name. Such records and company registers can show a new company before any list names it, though not its purpose. Confidence is moderate: the four companies’ purpose rests on the US Treasury’s statements alone.

**KJ-B. Commercial suppliers among the designated.** The report assesses that since 2021 the four governments’ designations have reached commercial suppliers of services used in cybercrime, fraud and intrusions, not only operators. None of the 19 groups with a company first designated up to 2020 includes a supplier; four of the 13 groups of 2021–2023 and 11 of the 21 of 2024–2026 do, with Garantex and a Cambodian scam-compound network in both. The designations tie the hosting providers Zservers and Media Land and the Garantex crypto exchange to LockBit ransomware, and Aeza Group to the Lumma, RedLine and Meduza infostealers. Confidence is moderate: the assessment rests on only 13 supplier groups, whose classification as suppliers is the report’s own based on the four governments’ designation and charge documents.

**KJ-C. Single-government state attribution.** The report assesses that a state-linked company’s tie to its state usually rests on one government’s attribution. For 17 of the 25 state-linked companies, only the United States states the tie in the designation and charge documents and joint advisories that the report reviewed. Analysts who take a company’s state tie from a designation into an actor profile therefore risk presenting one government’s attribution as settled. Confidence is moderate: UK, EU and Australian list entries may omit state ties that their governments make public elsewhere.

**KJ-D. Ended companies still listed.** The report assesses that, among the 19 companies registered or holding a registered branch in the EU, EEA, UK and Serbian company registers, those on the US Treasury’s SDN List stay on it after their registers record their end. All seven of the 19 that have ended were on the SDN List on 26/10/2026, so a screen built on that list can present an ended company as current. Confidence is moderate: the seven belong to only five groups, among them Garantex, the Intellexa Consortium and Aeza Group.

**KJ-E. The limits of a single-list screen.** The report assesses that a screen of one government’s list alone misses companies that other governments designate. Of the 129 companies still listed by at least one of the four governments at the data cut-off, a screen of the UK, EU or Australian list alone misses at least 95. Even a screen of the US list alone misses four: Tianjin Huaying Haitai, tied to APT10; Anxun Information Technology, known as i-Soon; “Impuls” LLC, tied to GRU Unit 29155; and XHOST Internet Solutions LP, a Zservers company. Confidence is moderate: for the US list the assessment rests on these four companies in four groups, and the UK and Australia disagree on whether XHOST Internet Solutions LP is an entity of its own.

## The Aeza case

A designation need not take a hosting provider off the internet. Aeza Group’s network, AS210644, announced 446 address blocks in the two weeks up to 01/07/2025, the day the US designated Aeza Group LLC, and still 360 in the two weeks up to 26/10/2026, 482 days later. RIPE Database records did change: on 27/10/2026, 103 address objects with earlier Aeza or Hypercore records were under the organisation of NetCrafters OÜ, an Estonian company that no government document in the report’s dataset names. For 14 of the 103, the changes that brought them there needed the credentials of a maintainer named for Aeza, unless the RIPE NCC made them. The report assesses that Aeza Group took part in these 14 changes. Confidence is moderate: who used the credentials is not tested. The report makes no finding on NetCrafters OÜ’s conduct.

## For defenders

- **Threat-intelligence teams.** Record in actor profiles the suppliers that the designations tie to named operations. For each state-linked company, record which governments tie it to its state, drawing on joint advisories as well as list entries.
- **Network-defence teams.** From the day a hosting provider is designated, search the RIPE Database regularly for the objects of its maintainers and follow its routing in RIPEstat (Annex C.6). Put on a watch list the blocks that the provider’s networks still announce. Add blocks that passed to other holders if the provider’s maintainers or networks took part in their administration or routing. The watch list is for review and not for blocking.
- **Screening teams.** Screen against all four governments’ lists and under every programme: the US designated Garantex under its Russia programme over three years before its first cyber designation. For the EU, screen also against Annex I to Regulation (EU) 2019/796 as amended: the Financial Sanctions Files export of 23/10/2026 did not carry the EU’s cyber listings of 13/07/2026, among them Media Land, LLC. Watch company registers from the day of a designation, and check the register status of every company of a designated group.

Table 11.2 of the report sets out the recommended actions with their sources. The dataset’s [identifier file](dataset/data/cyber-sanctioned-companies-v1.0-identifiers.csv) lists domains, address blocks, network numbers and actor names as research pivots, not as a block-list: check each value’s current use in routing data and in passive DNS before acting on it.

## Outlook

By 04/10/2027 the four governments’ cyber programmes will likely reach a further state-linked company and a further company that a government says was set up or used to evade a designation or to carry on a designated company’s business. Confidence in both is moderate. A further hosting, crypto-exchange or payment provider is also likely. There is a roughly even chance of a further company tied to the Chinese state. Confidence in the last two is low (section 11.1).

## Top intelligence gaps

Ten intelligence gaps were open at the data cut-off (section 11.5; Annex D.11). The five most significant:

- **GAP-01.** What company registers record for the 117 companies outside the EU, EEA, UK and Serbian company registers.
- **GAP-03.** Whether the designated companies or their groups still hold or use the domains, address blocks, network numbers and other identifiers that the census records.
- **GAP-04.** What the address space of the Aeza case serves, and whether it hosts the activity that the US and the UK describe in designating Aeza Group LLC.
- **GAP-08.** How NetCrafters OÜ relates to Aeza Group.
- **GAP-10.** Whether other governments make public elsewhere the state ties of the 17 state-linked companies for which only the United States states the tie in the documents reviewed.

## How to read the report

The findings are in the Executive Summary and in the Bottom Line that opens each of Chapters 3 to 11.

- **Threat-intelligence and network-defence teams:** state-linked contractors and institutes (Chapter 3), suppliers of services to cybercrime, fraud and intrusion (Chapter 4), the Aeza chain (Chapter 6), recommended actions (section 11.4) and the method for following a designated hosting provider’s address space (Annex C.6).
- **Screening, compliance and third-party-risk teams:** the Garantex chain (Chapter 5), companies tied to scam compounds (Chapter 7), lists and registers compared (Chapter 8), companies set up or renamed around a designation (Chapter 9) and divergence between governments (Chapter 10).

Annex A gives the type and group of every company. Annex B matches the actor, operation and malware names of Chapter 3 to MITRE ATT&CK and sets out the state ties in joint advisories.

## Method

- **Source grading.** Evidence is graded on the NATO/UK Admiralty system (section 2.4; Annex D.4). Table D.4 gives the grades by key judgement.
- **Probability and confidence.** Forecasts use the probability terms of US Intelligence Community Directive 203, each with its base rate. Key judgements state a confidence level (section 2.6).
- **Alternative readings.** Each key judgement is followed in its chapter by the strongest other account of the same record.
- **Competing hypotheses.** Section 6.4 weighs five hypotheses on NetCrafters OÜ’s relation to Aeza Group.
- **Framing.** Terms such as front company, bulletproof hosting and evasion of sanctions appear as a government’s description, attributed to it (section 2.5).
- **Individuals.** They appear by person code only and are not analysed.
- **Inquiries.** None were sent to named parties or to the designating governments before publication (Annex D.7).

## Repository contents

| File or folder | What it holds |
|---|---|
| [`ENB-INV-2026-001-v1.0.pdf`](ENB-INV-2026-001-v1.0.pdf) | The report |
| [`ENB-INV-2026-001-Executive-Brief-v1.0.pdf`](ENB-INV-2026-001-Executive-Brief-v1.0.pdf) | The Executive Brief |
| [`dataset/`](dataset/) | The census as a workbook and as CSV files, the identifier file and a [`README.md`](dataset/README.md) on the sheets and their limits |
| [`scripts/`](scripts/) | `check_figures.py`, which reproduces counts, shares and intervals that the report draws from the dataset; `ripestat_netcrafters.py`, which reproduces routing counts of section 6.3 from RIPEstat; their outputs; and the type and group of each company (Annex D.3) |
| [`archive/`](archive/) | The 441 addresses for which a copy in the Internet Archive was sought or saved (Annex D.7) |
| [`CHANGELOG.md`](CHANGELOG.md), [`CITATION.cff`](CITATION.cff) | Versions and corrections; citation data |

`check_figures.py` compares the dataset with the text of the report’s Word file. The Word file is not in this repository; the output of the script is.

## Right of reply

Any party named in the report that considers its factual representation inaccurate is invited to submit a written correction or response to belinda.alvarez.research@protonmail.com. Substantiated correction requests will be acknowledged within 14 calendar days of receipt and given a substantive response within 30 calendar days. Substantiated corrections will be incorporated into the next versioned release. On request, a response of reasonable length from a directly named party will be appended verbatim to the relevant chapter. Annex D.8 sets out the full terms, the publication basis of the report and its handling of personal data.

## About the author

Belinda Álvarez is an independent researcher. Her previous open-source investigation, V16-INV-2026-001 (https://github.com/belindaalvarez/spain-v16-connected-beacons-report), examined the certification, supply chains and cybersecurity of Spain’s connected V16 emergency beacons through a census of 301 device certificates. She holds a PhD in Social Anthropology from the University of Cambridge. Her research background is in the ethnographic and documentary analysis of institutions, political actors and informal networks, and the ties between them. She works in Spanish, English and French. She has no commercial relationship to, and has received no funding from, any party named in the report.

## Licence

- **Report, Executive Brief and written documentation:** CC BY 4.0. See [`LICENSE-REPORT`](LICENSE-REPORT).
- **Dataset:** CC BY 4.0, except the material from OpenSanctions (CC BY-NC 4.0) and quotations of government documents. See [`dataset/LICENSE.md`](dataset/LICENSE.md).
- **Scripts (the `.py` files in `scripts/`):** MIT License. See [`LICENSE-CODE`](LICENSE-CODE).

[`LICENSE`](LICENSE) sets out which licence covers each file. The licences cover the author’s own work. Third-party material that the report or the dataset cites or quotes stays under its publishers’ terms.

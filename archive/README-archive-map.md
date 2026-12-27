# Archive map

`archive-map.tsv` records every address for which a copy in the Internet Archive’s Wayback Machine (https://web.archive.org/) was sought or saved for the report ENB-INV-2026-001. Annex D.7 of the report sets out which copies Annex E gives.

## Columns

| Column | What it holds |
|---|---|
| `url` | The address as the report or the dataset gives it |
| `status` | `existing`: a copy found in the Archive. `created`: a copy saved for the report. `not archived`: no copy that shows the state the report relies on. `not checked`: not looked up |
| `snapshot_timestamp` | The date and time of the copy (UTC) |
| `archived_url` | The address of the copy |
| `notes` | The reason where there is no copy, and the form of the copy where it matters |

The file is tab-separated, in UTF-8. The addresses at aeza[.]net and netcrafters[.]tech are defanged in the `url` column. The addresses in `archived_url` open the Archive’s server.

## Counts

| Status | Addresses |
|---|---|
| `existing` | 122 |
| `created` | 165 |
| `not archived` | 111 |
| `not checked` | 43 |
| **Total** | **441** |

- Of the 165 copies saved, 141 are of 27/10/2026, three of 29/10/2026 and 21 of 03/11/2026.
- Of the 111 addresses without a copy that shows the state the report relies on, 68 had none in the Archive on 26/10/2026. For 33 the Archive had only copies from before 01/10/2026, for six its latest copy has HTTP status 202, and for one it had only a copy of the base page. Three could not be saved.
- The 43 addresses not looked up are too long for the Archive’s lookup service.
- Annex E gives 168 of the 287 copies: 119 found and 49 saved.

## Notes on the copies

- **Form.** Copies of RIPE Database and RIPEstat pages, of the RIPE NCC’s transfer statistics, of the two geolocation feeds, of the OpenSanctions search of section 6.2 and of the post cited in section 1.4 are given with id_ after the date and time, the form that returns the page as saved. The Archive’s usual view shows some of them as a blank page.
- **RIPE Database pages.** A copy shows the page as the database returned it on the day of the copy, which may differ from the readings dated in the report and the dataset. A copy of a version history gives the number and date of each version. The names, organisations and maintainers are on the pages of single versions.
- **The 103 address objects of Table C.2, part 3.** Thirty of their version histories have a copy: seven in Annex E and 23 in this file only.
- **Deleted objects.** Ten of the 103 were no longer in the RIPE Database on 29/10/2026 (Annex C.5). Their earlier names, organisations and maintainers are in the dataset’s identifier file, rows I-281 to I-290.
- **Pages without a copy.** No copy dated 01/10/2026 or later was found for the UK Sanctions List entry pages, the Greek register’s documents or most company-register pages (Annex D.7).

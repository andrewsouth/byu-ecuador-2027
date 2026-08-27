# BYU Ecuador 2027 program site

A single-page site for co-director review of the BYU interdisciplinary
sustainable development study abroad to Ecuador (May 14 to June 22, 2027):
calendar, day-by-day itinerary, partner scopes and RFP status, decision log,
and next steps.

Published with GitHub Pages from the `main` branch.

## Updating

The page is generated from the working master schedule
(`~/Claude/Ecuador Study Abroad/BYU_Ecuador_Summer_2027_Schedule.xlsx`):

```bash
python3 build.py
git add index.html && git commit -m "Refresh from workbook" && git push
```

`build.py` needs `openpyxl`. The calendar section is maintained inside
`build.py` itself; the itinerary, decision log, and partner scope tables read
straight from the workbook.

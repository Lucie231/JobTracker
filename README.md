# Job list

Every morning at about 07:00 UK time this repository reads Bertelsmann's career site
(jobsearch.createyourowncareer.com) and publishes the open internship, working-student and
entry-level roles as CSV files in [`data/`](data). An Excel spreadsheet imports them with
Power Query (Data > Get Data > From Web), so it always shows the roles that are open today.

| File | Excel tab |
| --- | --- |
| `data/internships.csv` | Internship |
| `data/working_students.csv` | Working student |
| `data/entry.csv` | Entry (trainee roles say "Trainee" under Anstellung) |

**Columns:** Business Unit, Unternehmen, Stadt, Land, Titel, Anstellung, Bereich
(Business / Creative / Data & IT), Sprachen, Link, Gefunden am (date the role first appeared).

**Left out on purpose:** open applications ("Initiativbewerbung"), Bertelsmann Stiftung roles,
school-pupil internships, and jobs whose business unit is unknown. The rules are at the top
of `job_tracker.py`.

## How it works
- `.github/workflows/daily.yml` runs `job_tracker.py --export data` each morning and saves
  the result. If the career site doesn't answer properly, yesterday's files are kept.
- `state/` caches each job's languages and first-seen date, so only new ads are read.

## Run it by hand
Actions > Daily job list > Run workflow.

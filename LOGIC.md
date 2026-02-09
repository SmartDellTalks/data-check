# How datacheck.py works

## What it does

The script reads a CSV with lead/company data, checks each row based on its "sub status", and spits out an Excel file with two extra columns: Result (VALID / INVALID / RECHECK) and Comment (what went wrong, if anything).


## General flow

1. Open the input CSV, figure out if it's comma or tab separated
2. Go row by row
3. Look at the "sub status" column to decide which checks to run
4. Parse the "req" column to understand what the row should look like
5. Run the checks, collect issues
6. Write everything to .xlsx with a frozen header and color-coded results


## Parsing the requirements

The `req` column is kind of messy. It's a pipe-separated string like:

```
Geo: France | Job_functions: Marketing | Job_level: Director + | Keywords: - | Company_size: 100+ | Industry: ANY | Comments: <p>some html</p>
```

The parser splits on `|`, then splits each piece on the first `:` to get key-value pairs. Comments come last and can have HTML in them, so I grab everything after `| Comments:` separately and strip the tags with BeautifulSoup.

One tricky case: sometimes there's no proper field label, just something like `IT Architect, Manager+ with keywords in title: Cloud, Security, Network / Networking`. The parser detects that pattern and stores it as a raw job titles block instead of treating the whole thing as a broken field.


## How title levels work

I have a lookup table that maps title keywords to a number. Higher = more senior:

- 0-5: Intern, Entry, Associate, Analyst, Coordinator, Specialist
- 6-8: Senior Employee, Advisor, Supervisor, Administrator
- 9-10: Engineer, Developer, Architect
- 11-12: Manager, Controller, Lead, Senior Manager
- 13-14: Director, Senior Director, Head, General Manager
- 15-17: Managing Director, VP, SVP, EVP
- 18: Partner
- 19: C-level (CEO, CTO, CIO, etc.)
- 20-22: President, Owner, Founder

When the requirement says "Director +", that means level 13 or above. The script scans the lead's title for any of these keywords and takes the highest match. If it's below the required minimum, that's a fail.


## Keyword matching

Keywords come from several places:
- The explicit `Keywords` field in req
- The `Job Titles / Functions` field
- Compound requirements like `Manager+ with keywords in title: X, Y, Z`
- Inside the comments (looks for `Keywords:` and `Job Area:` mentions)

Slash-separated alternatives like "Network / Networking" get expanded into separate tokens so either one can match.

Matching is simple: case-insensitive substring search. If the title contains at least one required keyword, it passes.


## The four sub-status checks

### N/A: Title/PL Summary

Just checks the title. Two things:
1. Is the job level high enough? (e.g. Director+ means level 13 minimum)
2. Does the title contain at least one of the required keywords or job function terms?

That's it. No prooflink, no company data, nothing else.


### N/A: Other (auto)

This one checks company and lead data more broadly:
1. Company size -- parse the employee count range, compare with the minimum (like "500+"). Skipped if req says ANY or ABM.
2. Industry -- check against allowed list, or make sure it's not in an exclusion list (like "ANY Excluding Education, Government").
3. Job level -- same level check as Title/PL Summary.
4. Keywords OR job functions -- if both lists exist, at least one needs to match. OR logic, not AND.
5. Email domain -- just flags if someone has a gmail/yahoo/hotmail address instead of a corporate one.


### N/A: Prooflink

Checks the prooflink URL. It should be one of:
- `linkedin.com/in/` (personal profile, not a company page)
- `zoominfo.com/p/` (person page)
- An official website where the domain matches the lead's email domain

Common failure: LinkedIn URL that goes to `/company/` or is just `/some-name` without the `/in/` part.


### N1: NWC

Simplest one. Just looks at the `status` column:
- Empty or "valid" -> VALID
- "a" -> INVALID (retired lead)
- "!" -> INVALID (suspicious lead)
- "r", "no info", "no company match" -> RECHECK (needs manual review)


## Output

Default output is .xlsx with:
- First row frozen so the header stays visible when scrolling
- Auto-filter on all columns
- Result cells colored green (VALID), red (INVALID), or yellow (RECHECK)
- Columns auto-sized up to 50 chars wide

You can also pass `-o something.csv` if you want plain CSV instead.


---


# Notes on geo/country checking at scale

Right now the script doesn't validate geography. Here's how I'd approach it if we needed to, especially with 50-70k rows.

## The problem

Requirements say things like "Geo: France, Germany, UK" or "Geo: US, Canada (exclude Quebec)" but the location column usually has a city or region, not a country. So you need a way to figure out what country "Greater London" or "Bavaria" or "San Francisco Bay Area" belongs to.

## How I'd do the location-to-country mapping

Calling a geocoding API for every row would be way too slow at 70k rows and you'd hit rate limits. Instead:

**Option 1 (what I'd start with):** Build a static lookup file, basically a CSV that maps known locations to countries:

```
sydney -> AU
melbourne -> AU
bavaria -> DE
greater london -> GB
san francisco -> US
quebec -> CA
```

Load it into a dict at startup. Fast, simple, predictable. The downside is you have to add new entries manually when you see locations you haven't mapped yet. But in practice most datasets reuse the same few hundred cities.

**Option 2 (fallback):** Use the `pycountry` library which knows all country names and their states/provinces. It won't know cities but it'll catch cases where the location already contains a country name or state name.

**Option 3 (if you really need full coverage):** Use `geopy` with the Nominatim geocoder, but batch all unique locations first, not per-row. With 70k rows you probably have maybe 2-3k unique locations, so you'd only make 2-3k API calls instead of 70k.

## Parsing the geo requirements

The geo field has a few patterns:
- Simple country list: `France, Germany, UK` -- just split on commas
- Country with exclusion: `US, Canada (exclude Quebec)` -- parse the exclusion in parens
- Country with city restriction: `Australia : Sydney & Melbourne Only` -- parse city list after the colon
- Region names: `EMEA`, `APAC`, `DACH` -- need a hardcoded mapping to expand these into country lists

## Performance at 50-70k rows

The main thing: **cache everything**.

- Many rows share the same `req` string (same campaign). Parse it once, reuse the result. With maybe 30-50 unique campaigns in 70k rows, that's a huge saving.
- Same for locations. Cache the country lookup so you only resolve each unique location once.
- If it's still slow, you could split the work across CPU cores with multiprocessing, but honestly with caching it should run in under a minute on a normal machine.
- Read/write in chunks if memory is a concern, but 70k rows with these columns is probably 100-200 MB at most, which is fine.

Realistically, about 95% of locations will resolve automatically and the remaining 5% can be flagged as RECHECK for someone to look at manually.

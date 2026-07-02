# Maria's School Search — Steps in Excel / Numbers

**Goal:** Find the best school(s) for Maria using two datasets:
- `Crime_2015` (columns: `CITY`, `ViolentCrime`, `Murder`, `Robbery`, `PropertyCrime`, `Burglary`, `Theft`, `MotorVehicleTheft`)
- `CollegeScorecard2` (columns: `uid`, `RANK`, `UNIVERSITY`, `CITY`, `Courses`, `AcademicScore`, `Staff/TeacherRatio`, `Citation Index`, `NPCURL`)

Maria's three criteria: **1) city safety, 2) IT/Management degree offered, 3) school ranking.**

---

## Step 1 — Open both files
1. Open `CollegeScorecard2_1_.xlsx` — this will be your main working file.
2. Open `Crime_2015_1_.xlsx` in a second window/tab so you can copy its data in, or keep it open to reference with a lookup formula.

## Step 2 — Clean and check the data
1. In `CollegeScorecard2`, scan the `Courses` column. Notice it isn't fully standardized — values include `IT`, `IT/Management`, `IT/management` (lowercase), `IT/Medical/Arts`, `ITArchitecture`, `Electrnoics/IT/Biomedical`, etc.
2. Standardize casing/spelling if needed (Find & Replace, or a helper column with `=LOWER(TRIM(cell))`) so all IT-related programs are easy to filter consistently.
3. Check the `CITY` column in both sheets — some crime city names have trailing text like "Seattle ..." or "New York City ...". Make sure city names match between the two sheets before you try to join them (trim spaces, remove ellipses, standardize spelling).

## Step 3 — Filter for Criterion #2: IT/Management degree offered
1. Select the data range in `CollegeScorecard2` and turn it into a Table (Excel: **Insert > Table**; Numbers: **Format as Table** or just use the header row for sorting).
2. Use the filter dropdown on `Courses` and select only rows containing "IT" (or use a helper column with a formula like:
   `=ISNUMBER(SEARCH("IT",[@Courses]))`
   to flag IT-related programs, then filter on TRUE).
3. This narrows the school list to only those offering an IT/Management-related degree.

## Step 4 — Bring in Criterion #1: City safety
1. Add a helper column in `CollegeScorecard2` called **TotalCrimeIndex** (or use `ViolentCrime` + `PropertyCrime` as a simple combined safety score — lower = safer).
2. Use `VLOOKUP` / `XLOOKUP` (Excel) or `LOOKUP` (Numbers) to pull the matching city's crime numbers from `Crime_2015` into `CollegeScorecard2`, matching on `CITY`:
   - Excel: `=XLOOKUP([@CITY], Crime_2015!$A:$A, Crime_2015!$B:$B)` for `ViolentCrime`, repeat for `PropertyCrime`.
   - Numbers: `=LOOKUP(CITY_cell, Crime_2015::CITY_range, Crime_2015::ViolentCrime_range)`
3. Create a combined safety score column, e.g. `=ViolentCrime + PropertyCrime` (lower number = safer city). Optionally weight violent crime more heavily since it's a bigger safety concern:
   `=ViolentCrime*2 + PropertyCrime`

## Step 5 — Bring in Criterion #3: School ranking
1. The `RANK` column already gives each school's rank (lower number = better rank, assuming rank 1 = best).
2. Sort or filter to confirm you understand the scale (check min/max with `=MIN(RANK)` and `=MAX(RANK)`).

## Step 6 — Score and rank schools overall
1. Since RANK, crime score, and academic score are on different scales, normalize them so they can be combined fairly. Use a min-max normalization formula for each metric, e.g.:
   `=(value - MIN(range)) / (MAX(range) - MIN(range))`
2. Build a **Composite Score** column combining the normalized metrics, e.g.:
   `=NormalizedRank*0.4 + NormalizedSafety*0.4 + NormalizedAcademicScore*0.2`
   (adjust weights based on how much Maria cares about each factor — ask her if unsure.)
3. Sort the table by Composite Score (best to worst) using **Data > Sort**.

## Step 7 — Present the results
1. Filter to just the top 5–10 schools by Composite Score.
2. Create a simple bar chart (Insert > Chart) showing Composite Score by University, or a table showing RANK, City, Crime Score, and Courses side by side.
3. Save/export as a clean summary sheet (or PDF) to share with Maria, highlighting the top recommendation and why it fits all three criteria.

---

### Tips
- Keep the raw data sheets untouched — do all filtering/scoring in a copy or a new sheet, so you can always trace back to the source numbers.
- Document your weighting choices in a note/cell comment so Maria understands how the ranking was built and can adjust if her priorities differ.

# Sample data

Small workbooks to try the tool and to check that it behaves as documented. All of them use the **default sheet layout**
(date in column C, time in column D, first tag in column F, tag names in row 6, descriptions row 7, units row 11, data from row 15),
so leave *Sheet layout* untouched. In the tool, paste the full path to each file (or use *Browse*).

Run `python tests/smoke_test.py` from the repository root to execute all the checks below automatically.

## 1. Tag selection and numbers stored as text

```text
TAG SELECTION TEST (step 2 "Choose the tags to extract") + NUMBER TEST
======================================================================
Step 1 settings:
  File 1            : samples/test_file1_select_workbook.xlsx
  File 2 (tag list) : samples/test_file2_select_tags.xlsx
  Everything else   : leave as it is (no merge, no header row in File 2)

What is in the files
  - File 1 has 2 sheets, 60 rows each (one reading per minute):
      "Unit11"  01-01-2026 08:00 - 08:59   11FC001.PV  11FC002.PV  11FC003.PV  11FC001.SV  11FIC004.PV  11LC005.PV  11TI010.PV
      "Unit12"  01-01-2026 09:00 - 09:59   12FC001.PV  12FC002.PV  12FC003.PV  12PI020.PV
  - File 2 lists those 11 tags plus 2 that are not in File 1: 11FC009.PV and 99XX999.PV.

Expected after "Search tags":
  13 tags searched, 11 found, 2 not found, 2 sheets read.


A) Choose the tags (step 2): pick "Only some tags", type the text, and check the preview
-----------------------------------------------------------------------------------
  Typed text             -> Tags that will be extracted
  FC.PV                  -> 7 of 11: 11FC001.PV, 11FC002.PV, 11FC003.PV, 11FIC004.PV, 12FC001.PV, 12FC002.PV, 12FC003.PV
                            (11FIC004.PV is included on purpose: F, C, ".", P, V all appear in it in that order.
                             A notice says 1 more tag of your list matches but was not found: 11FC009.PV)
  11FC.PV                -> 4 of 11: 11FC001.PV, 11FC002.PV, 11FC003.PV, 11FIC004.PV   (no 12... tags)
  FC00                   -> 8 of 11: the 7 above + 11FC001.SV
  11FC001.PV, TI.PV      -> 2 of 11: 11FC001.PV (exact name, so only that tag) and 11TI010.PV
  PI                     -> 1 of 11: 12PI020.PV
  99XX                   -> 0 tags. Notices: "No found tag matches: 99XX" and "1 more tag in your tag list also matches but
                            was not found in the workbook" (that is 99XX999.PV). Extract data stays disabled.
  ZZZ                    -> 0 tags. Notice: "No found tag matches: ZZZ". Extract data stays disabled.
  (upper/lower case does not matter: fc.pv gives the same as FC.PV; you can also put one entry per line)
  "All the found tags" -> 11 of 11.


B) Extract with the text  FC.PV  (step 3, leave the other options as they are)
------------------------------------------------------------------------------
  - Result: 7 tags with data, 120 timestamp rows, 1 Excel file.
  - Sheet "Tag data": column A = timestamp, then exactly these columns in this order:
      11FC001.PV  11FC002.PV  11FC003.PV  11FIC004.PV  12FC001.PV  12FC002.PV  12FC003.PV
    Rows 1-3 = tag name / description / unit, data from row 4.
  - The 11... columns are filled for the first 60 rows (08:00-08:59) and empty after;
    the 12... columns are empty for the first 60 rows and filled for the last 60 (09:00-09:59).
  - Tick "Extract only from a timestamp" with start 01-01-2026 09:00:00 (same FC.PV selection): 60 timestamp rows and
    only three columns, 12FC001.PV, 12FC002.PV, 12FC003.PV (tags with no data in the range are left out of the sheet).
    The file is named tag_data_from_01-01-2026_090000_to_end.xlsx.


C) Numbers stored as text (all in tag 11FC002.PV, its first 6 readings, and one boolean in 11LC005.PV)
-------------------------------------------------------------------------------------------------
  Source cell (text)   -> Output cell
  "12.5"               -> 12.5      (number)
  " 7 "                -> 7         (number)
  "1,234.5"            -> 1234.5    (number)
  "Bad"                -> Bad       (stays text - it cannot be a number)
  "1e3"                -> 1000      (number)
  "1,23,456"           -> 123456    (number)
  Problems and notes in the live view show:
    info: 5 values were text that holds a number ... were written as real numbers
    warn: Tag '11FC002.PV' - 1 reading is not a number (for example 'Bad') and was kept as text.
  To see the boolean (TRUE in the first reading of 11LC005.PV -> 1) extract with "All the found tags" (11 tags,
  120 rows): the first 11LC005.PV cell is the number 1, the next one is 600.1.


D) Leave one tag out (Remove / Restore in step 2)
-------------------------------------------------
  Works with "All the found tags" and with "Only some tags". Each listed tag has a Remove button.
  1. Pick "All the found tags": the list shows all 11 tags. Press Remove next to 11TI010.PV.
       -> "10 of 11 found tags will be extracted", "1 removed by you", and a "Removed (1): 11TI010.PV  Restore  Restore all" box.
  2. Press Restore (or Restore all): back to "11 of 11".
  3. Pick "Only some tags", type  FC.PV  (7 tags) and Remove 12FC003.PV -> "6 of 11 found tags will be extracted".
     Change the text to  12FC  -> only 12FC001.PV and 12FC002.PV are listed ("2 of 11"); 12FC003.PV stays in the Removed box
     (it stays left out) until you press Restore. Put the text back to  FC.PV  and press Extract data: 6 tags, 120 timestamp rows.
  4. Run "Search tags" again: all removals are cleared.
```

## 2. Base tags and their siblings

```text
SIBLING TEST (base tags in File 2) + REMOVING TAGS IN STEP 2
=============================================================

The rule
--------
  A name in File 2 that ENDS WITH  .PV  .SV  .MV  or  .MODE  (any upper/lower case) is searched exactly as typed.
  Any other name is a "base tag" and is searched as its four siblings:  <name>.PV  <name>.SV  <name>.MV  <name>.MODE
  Example: 11FC001 -> 11FC001.PV, 11FC001.SV, 11FC001.MV, 11FC001.MODE
           12LC001.SV -> only 12LC001.SV (its siblings are NOT searched)

Step 1 settings:
  File 1            : samples/test_file1_siblings_workbook.xlsx
  File 2 (tag list) : samples/test_file2_siblings_tags.xlsx
  Everything else   : leave as it is (no merge, no header row in File 2, "Ignore upper/lower case" OFF for the first run)

What File 1 has (2 sheets, 60 rows each, one reading per minute)
  "Unit11"  01-01-2026 08:00 - 08:59
      11FC001.PV  11FC001.SV  11FC001.MV  11FC001.MODE (text: AUTO, then MAN from the 31st reading)
      11FC002.PV  11FC002.SV  11FC002.MV                 (no MODE column on purpose)
      11TI010.PV
      11FC001.SP   <- looks like 11FC001 but is NOT one of the four siblings, so a base search must not pick it up
      11FC0010.PV  <- look-alike name, must not be picked up by 11FC001 either
  "Unit12"  01-01-2026 09:00 - 09:59
      12LC001.PV  12LC001.SV  12LC001.MV  12LC001.MODE
      12PI020.PV

What File 2 lists (column A, 9 entries, in this order)
  11FC001      base  -> 4 siblings, all found
  11FC002      base  -> 4 siblings, 3 found (11FC002.MODE does not exist)
  12LC001.SV   ends in .SV -> searched as is; 12LC001.PV/.MV/.MODE are NOT searched
  11TI010.PV   ends in .PV -> searched as is
  99XX999      base  -> nothing exists, all 4 siblings not found
  11FC009.PV   ends in .PV -> not in the workbook, not found
  11FC001.PV   ends in .PV, but it is already one of the siblings of 11FC001, so it is dropped as a repeat
  11FC001.SP   does not end in .PV/.SV/.MV/.MODE, so it is a base tag: 11FC001.SP.PV ... .MODE, none exist
  12pi020      base in lower case -> 12pi020.PV ... (only matches 12PI020.PV when ignoring upper/lower case)


A) Step 1 - "Search tags"   (Ignore upper/lower case OFF)
-----------------------------------------------------------
  Counters:  9 entries in File 2 (5 base tags expanded to siblings) | 23 tags searched | 9 found | 14 not found | 2 sheets read
  Found (9): 11FC001.PV  11FC001.SV  11FC001.MV  11FC001.MODE  11FC002.PV  11FC002.SV  11FC002.MV  12LC001.SV  11TI010.PV
  The results table has a "Base tag (File 2)" column: 11FC001 for its four siblings, empty for names that were searched as typed.
  Live view / Problems and notes:
    warn  2 base tags with no sibling found: 99XX999, 11FC001.SP
    info  4 siblings not in the workbook: 11FC002.MODE, 12pi020.SV, 12pi020.MV, 12pi020.MODE
    warn  Tag '12pi020.PV' not found as typed, but '12PI020.PV' exists on sheet 'Unit12'
    warn  1 tag not found: 11FC009.PV
  The reports (tag_search_report.txt / .xlsx) list the same 23 tags and say which base tag each sibling came from.

  Tick "Ignore upper/lower case and spaces around tag names" and search again:  23 searched | 10 found (12pi020.PV is now found).


B) Step 2 - choose the tags, and Remove / Restore
--------------------------------------------------
  "All the found tags": the list shows the 9 found tags, each with a Remove button.
    - Remove 11FC001.MODE  -> "8 of 9 found tags will be extracted", "1 removed by you",
                              box "Removed (1): 11FC001.MODE  Restore  Restore all".
    - Restore              -> "9 of 9" again.
  "Only some tags":
    - type  11FC001        -> 4 of 9: 11FC001.PV, .SV, .MV, .MODE  (not 11FC001.SP, not 11FC0010.PV: they are not in the found list)
    - Remove 11FC001.MODE  -> 3 of 9
    - change the text to   11FC001, 11FC002  -> 6 of 9 (11FC001.PV/.SV/.MV + 11FC002.PV/.SV/.MV). 11FC001.MODE stays in the
                              Removed box, so it stays left out until you press Restore.
  Run "Search tags" again: all removals are cleared.


C) Step 3 - "Extract data"
---------------------------
  All 9 found tags: 9 tags with data, 120 timestamp rows, 1 Excel file. Columns in this order:
      11FC001.PV  11FC001.SV  11FC001.MV  11FC001.MODE  11FC002.PV  11FC002.SV  11FC002.MV  12LC001.SV  11TI010.PV
    The Unit11 columns are filled for the first 60 rows (08:00-08:59), 12LC001.SV for the last 60 (09:00-09:59).
    First row: 11FC001.PV = 100, .SV = 100, .MV = 40, .MODE = AUTO, 11FC002.PV = 200, .SV = 200, .MV = 55, 11TI010.PV = 78.
    Problems and notes: warn  Tag '11FC001.MODE' - 60 readings are not numbers (for example 'AUTO', 'MAN') and were kept as text.
  With 11FC001.MODE removed in step 2: 8 tags (no 11FC001.MODE column), 120 rows, and no warning about text.
  With the text  11FC001, 11FC002  (11FC001.MODE removed): 6 tags, 60 rows (Unit11 only).
```

## 3. Merging workbooks and repeated timestamps

```text
MERGE TEST - how to use these files
===================================
Note: every tag here ends in .PV (TAG_A.PV, TAG_B.PV ...). A name in File 2 that ends in .PV/.SV/.MV/.MODE is searched exactly as
typed; a name without one of these endings is expanded to its four siblings (see README_sibling_test.txt).

Step 1 settings:
  File 1                : samples/test_file1_workbook.xlsx
  [x] Merge more workbooks into File 1, list (in this order):
                          samples/test_file1b_merge_book2.xlsx
                          samples/test_file1c_merge_book3.xlsx
  File 2 (tag list)     : samples/test_file2_tags_merge.xlsx

What it exercises:
  - book2 has a sheet named "Jan" like File 1's, so it shows up as "Jan [test_file1b_merge_book2]"
  - book2 "Jan" overlaps File 1's first 100 minutes for TAG_A.PV (duplicate timestamps -> extra rows)
  - book2 "Jan" has an empty cell and a text value ("BAD") in TAG_A.PV
  - TAG_E.PV exists only in the merged workbooks (book2 "Mar", book3 "Apr")
  - TAG_MISSING.PV is in the tag list but nowhere in the data -> "Not found"

Expected (step 1): 5 tags searched, 4 found, 1 not found, 7 sheets read in 3 workbooks.

Expected (step 3, extract all data) - repeated timestamps go to extra sheets, one reading per timestamp per sheet:
  - "Tag data" sheet: 4,670 timestamp rows, one column per tag, no timestamp repeated in it.
  - The 1st reading of a repeated timestamp stays in "Tag data"; the 2nd reading goes to "Dup 2 - <tag>",
    the 3rd to "Dup 3 - <tag>", and so on. No sheet contains the same timestamp twice.
  - Here: "Dup 2 - TAG_A.PV" (85 timestamps) and "Dup 2 - TAG_B.PV" (100 timestamps).
    Column C of each Dup sheet shows which source sheet the reading came from.
  - The summary workbook shows the same counts in "Duplicate timestamps" / "Duplicate sheet".

Time-range check: tick "Extract only from a timestamp", start 01-01-2026 00:30:00, end 02-04-2026 00:00:00
  = 3,200 timestamp rows, with Dup 2 - TAG_A.PV (60 timestamps) and Dup 2 - TAG_B.PV (70 timestamps).

Three-way overlap check (gives 3rd readings, so "Dup 3" sheets):
  Merge list: samples/test_file1b_merge_book2.xlsx, then samples/test_file1d_merge_book2_copy.xlsx
  (book2 twice, so its data overlaps File 1 and itself). Same tag list.
  Expected: 4,620 timestamp rows in "Tag data", and
    TAG_A.PV: Dup 2 - TAG_A.PV and Dup 3 - TAG_A.PV (285 repeated timestamps)
    TAG_B.PV: Dup 2 - TAG_B.PV and Dup 3 - TAG_B.PV (100 repeated timestamps)
    TAG_E.PV: Dup 2 - TAG_E.PV (200 repeated timestamps)

Live view: click "Live view" in the bar at the bottom of the page while a step runs.
```

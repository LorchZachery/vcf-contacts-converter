---
name: vcf-contacts-converter
description: "Contact file converter and cleaner that runs tested scripts on real contact files instead of retyping them. Use it when someone has a spreadsheet or Excel sheet of names and phone numbers (a club, team, class or member list) and asks how to get them into their phone contacts, or wants to convert CSV to VCF, Excel to VCF (xlsx), VCF to Excel or VCF to CSV, import contacts to iPhone, Android or Google Contacts from CSV, Excel or VCF, export iPhone contacts to Excel, merge duplicate contacts, clean up contacts, open or edit a VCF file, split a VCF file, or asks why contacts imported wrong. Handles Google Contacts CSV, Outlook CSV and vCard 2.1, 3.0 and 4.0 from iPhone, iCloud, Android and Outlook. Merges duplicates across files, combines contact files, splits a big VCF into smaller files or one per contact, fixes garbled accents and old vCard 2.1 files, and formats phone numbers with country codes. Every run reports contacts in and out and anything a format can't hold."
license: MIT
compatibility: Python 3.9+ standard library. Works offline; no account, no upload.
metadata:
  author: Lorch Labs LLC
  version: "1.1.0"
---

# VCF Contacts Converter

Convert, merge and clean contact files (.vcf, .csv, .xlsx) with deterministic scripts. Address books hold hundreds or thousands of people: **never retype contacts or write a .vcf or .csv by hand in the chat**. Run the scripts, then report what they printed.

## Ground rules (always)

- **Inspect first.** Run `info.py` on every input. It names the format, counts contacts, and finds problems the user may not know about: duplicates, old vCard 2.1, garbled accents, contacts with no name, columns it couldn't place.
- **Never change the user's file.** Scripts write a new file (`name-contacts.vcf`, `name-merged.vcf`...) or `-o`. Give the user the output path.
- **Report every change and warning**: contacts in and out, duplicates merged, columns not recognized, photos or fields left out of a CSV. Never summarize a warning away.
- **Merging is the user's call.** Run `dedupe.py --dry-run` first and show the groups; merge only when they agree. Contacts that share only a name are never merged unless the user asks (`--match phone,email,name`).
- **Contacts are personal data.** Work on the files locally; don't paste whole address books into the chat or send them anywhere. Show a few example rows, not the full list.
- **Phone formatting needs a country.** Use `--phone-format e164` only with `--country-code` (ask which country the numbers are from); numbers that can't be formatted safely are left as they were and listed.

## Running the scripts

Scripts are in `scripts/` next to this file and need only Python 3.9+. Paths are relative to this skill's folder, for example `python3 scripts/info.py ~/Downloads/contacts.vcf`. Every script has `--help`, prints a markdown report by default and JSON with `--json`. Exit code 0 is success; 1 is bad input or arguments (the message says why). On Windows, use `py` (or `python`) if `python3` isn't found.

**The user didn't say where the file is?** Don't ask for a path. Run `info.py` with no file (or `find_files.py`, with a folder to look in another place): it lists the likely files in Downloads, Desktop and Documents, newest first, with the next command. Name the one you are about to use, so the user can say if it's the wrong one. It reads only file names and the names inside zips.

Input format is detected from the content: vCard 2.1, 3.0, 4.0 (also UTF-16 and cut-off files), Google CSV, Outlook CSV, any spreadsheet CSV (comma, semicolon or tab; header row or not) and Excel `.xlsx`. Old `.xls` and Numbers files must be saved as .xlsx or .csv first.

Output format comes from `--to` or the `-o` extension:

| `--to` | Writes | Use for |
|---|---|---|
| `vcf` (default for `.vcf`) | vCard 3.0, UTF-8 | iPhone, iCloud, Mac Contacts, Google, Android, Outlook |
| `vcf4` | vCard 4.0 | apps that ask for 4.0 |
| `google` | Google Contacts CSV | contacts.google.com import |
| `outlook` | Outlook CSV | Outlook, Outlook.com import |
| `csv` (default for `.csv`) | plain spreadsheet, UTF-8 with BOM | opening in Excel, Numbers, Google Sheets |

No code execution available? Explain what the script would do and point the user to the repository; don't rewrite an address book by hand.

## Which script for which request

| The user says | Run |
|---|---|
| "What's in this file?", "why did only some contacts import?", "open this VCF" | `info.py FILE` |
| "Convert CSV to VCF", "Excel to VCF", "import this spreadsheet to my iPhone" | `convert.py FILE.csv -o contacts.vcf` (or `.xlsx`) |
| "VCF to Excel", "VCF to CSV", "export iPhone contacts to Excel" | `convert.py FILE.vcf -o contacts.csv` |
| "Export to Excel" (an .xlsx can't be written; a UTF-8 CSV opens in Excel) | `convert.py FILE.vcf -o contacts.csv` |
| "Make it importable into Google Contacts / Outlook" | `convert.py FILE --to google -o google.csv` / `--to outlook` |
| "Merge duplicate contacts", "clean up contacts" | `dedupe.py FILE --dry-run`, then `dedupe.py FILE -o clean.vcf` |
| "Combine these contact files into one" | `dedupe.py A.vcf B.csv -o all.vcf` (merges duplicates) or `convert.py A B -o all.vcf` (keeps them) |
| "Accents look wrong", "JosÃ© instead of José", "Android VCF imports garbled" | `convert.py FILE --fix-encoding -o fixed.vcf` (vCard 2.1 is rewritten as 3.0 automatically) |
| "Split VCF file", "too many contacts for Google" | `convert.py FILE --split 3000 -o part.vcf`; one file per contact: `--one-per-file` |
| "Add country codes", "WhatsApp doesn't find my contacts" | `convert.py FILE --phone-format e164 --country-code 1 -o out.vcf` |
| "Leave out the photos", "file too big" | add `--no-photos` |

## Workflow

1. **Inspect**: `python3 scripts/info.py FILE...`. Read "Issues found" and "Suggested fixes".
2. **Check the column mapping** for spreadsheets: `info.py` lists which column became which field and which columns it didn't recognize (those go into each contact's notes by default). If a column was missed or misread, rerun with `--map "Column name=field"`, e.g. `--map "Member=fn" --map "Cell #=phone:cell"`, or `--map "Joined=skip"` to ignore one. Fields are listed in `references/formats.md`. Names written "Last, First" are split correctly.
3. **Ask only what changes the result**: which app the contacts are going to (picks the output format), whether to merge duplicates, and the country for phone formatting.
4. **Run** `convert.py` or `dedupe.py`. To merge and also fix encoding, format phones or map columns, run `convert.py` first (to a .vcf), then `dedupe.py` on its output with the final `-o` and `--to`. Check groups the merge report flags as "different names": a shared home or office number joins different people; rerun with `--ignore-phone "NUMBER"`.
5. **Report** in this shape:

```markdown
**Done:** <what was made, where>

| | Count |
|---|---|
| Contacts read | ... |
| Duplicates merged | ... |
| Contacts written | ... |

- <each change the script listed>
- <each warning, in plain words>

Output: `<path>`
Next: <one line on how to import it, from references/import-guides.md>
```

6. Tell the user how to import the file into the app they named, from `references/import-guides.md`, and suggest keeping the original file until they've checked the result.

## References

- `references/formats.md`: what each format holds, the column names recognized, `--map` fields, what is lost in CSV.
- `references/import-guides.md`: export and import steps for iPhone, iCloud, Mac, Google Contacts, Android and Outlook, and common import errors.
- `references/duplicates.md`: how duplicates are matched and merged, and what to check before merging.

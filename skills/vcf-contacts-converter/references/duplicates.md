# Finding and merging duplicates

## How duplicates are matched

- **Phone**: digits only, compared on the last 10 digits when a number has at least 10 (so `+1 (555) 123-4567`, `555.123.4567` and `0015551234567` match). Shorter numbers must match exactly and need at least 7 digits; short codes are ignored.
- **Email**: case-insensitive exact match.
- **Name** (only with `--match phone,email,name`): accents, case, punctuation and word order ignored (`Park, Chris` = `Chris Park`). Different people share names, so name-only matches are listed but not merged by default.

Matching is transitive: if A shares a phone with B and B shares an email with C, all three merge into one.

Comparing on the last 10 digits means two numbers from different countries with the same last 10 digits would match. This is rare; check the groups in the dry run.

## How a group is merged

- The contact with the most complete name (most name parts filled in) is the base.
- Phones, emails, addresses, websites and groups from every contact are combined, without repeats (phone types are combined too).
- Single-value fields (company, job title, department, birthday, nickname): the base wins. If another contact had a different value, it is added to the notes ("Other company: Globex") and listed under the group in the report, so nothing is lost.
- Notes are joined. The first photo found is kept.

## Before merging

1. Run `dedupe.py FILES --dry-run` and show the user the groups (or a sample of a long list). Point out groups with conflicts and groups flagged "different names": usually a nickname or typo, but a landline shared by a family or an office switchboard joins different people.
2. If a shared number shouldn't merge people, rerun with `--ignore-phone "NUMBER"` (repeatable). That number then matches nothing, while other phones and emails still do.
3. Merge with `-o`, keep the original, and suggest importing the result into a fresh account or after removing the old contacts, otherwise the app will still hold the old duplicates.

# Export and import guides

Menu names change between versions; if a step doesn't match, search the app's help for "import contacts".

## iPhone

- **Import a .vcf**: send the file to yourself (Mail, Messages, AirDrop or save it in Files) and tap it. iOS shows the contacts and an **Add All N Contacts** button. If iCloud Contacts is on, they sync to your other Apple devices.
- **Import a CSV or Excel file**: the iPhone can't read CSV. Convert to .vcf first: `convert.py contacts.csv -o contacts.vcf`.
- **Export all contacts**: Contacts app > Lists > touch and hold **All Contacts** (or a list) > Export. Or on iCloud.com > Contacts, select all, then Export vCard.

## iCloud.com and Mac

- **iCloud.com**: Contacts > the add button > Import Contact, and choose the .vcf.
- **Mac Contacts**: File > Import, choose the .vcf. To export: select contacts, File > Export > Export vCard.

## Google Contacts and Android

- **Import**: contacts.google.com > Import (left sidebar) > Select file (.vcf or .csv) > Import. Google asks for 3,000 contacts or fewer per file; split bigger files with `--split 3000`. An account holds up to 25,000 contacts.
- Imported contacts get a label with the import date, so you can find (and undo) the batch. Google also offers **Merge & fix** for duplicates afterwards.
- **Android**: contacts saved in your Google account appear on the phone. Without Google: Contacts app > Fix & manage (or Settings) > Import from file, and pick the .vcf.
- **Export**: contacts.google.com > Export > Google CSV, Outlook CSV or vCard (for iOS Contacts).
- In a Google CSV, birthdays are `YYYY-MM-DD` (or `--MM-DD` with no year) and phone numbers should start with `+country code`.

## Outlook

- **Outlook.com and new Outlook**: People > Manage contacts (or the ... menu) > Import contacts, and choose a CSV. Use `--to outlook`.
- **Classic Outlook for Windows**: File > Open & Export > Import/Export > Import from another program or file > Comma Separated Values, then pick the Contacts folder. For a .vcf, opening it imports one contact at a time; prefer the CSV.

## Common import problems

| Problem | Likely cause | Fix |
|---|---|---|
| Only one contact imported | The app reads one card per file (classic Outlook) | Use the CSV route, or `--one-per-file` |
| Accents garbled (Ã©, =C3=A9) | vCard 2.1 quoted-printable, or a CSV saved in another encoding | `convert.py FILE --fix-encoding -o fixed.vcf` |
| Phone numbers lost their + or turned into 1.55E+10 | Excel treated them as numbers | Convert from the original file; don't re-save the CSV in Excel |
| Everything landed in Notes or the name field | Columns not recognized | Check `info.py`'s column list and rerun with `--map` |
| Duplicates after import | Same people already in the account | Merge before importing: `dedupe.py old.vcf new.csv -o all.vcf` |
| "File too large" | Photos inside the .vcf, or too many contacts | `--no-photos`, `--split 3000` |

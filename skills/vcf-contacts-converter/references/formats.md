# Contact file formats

## vCard (.vcf)

| Version | Where it comes from | Notes |
|---|---|---|
| 2.1 | Older Android phones, Nokia, some Outlook exports | Accents often stored as quoted-printable (`=C3=A9`). iPhone and Google can garble these; `convert.py` rewrites them as 3.0 UTF-8 |
| 3.0 | iPhone, iCloud, Mac Contacts, Google "vCard (for iOS Contacts)" | Most widely accepted. Default output |
| 4.0 | Newer apps, CardDAV servers | Use `--to vcf4` only when an app asks for it |

One .vcf can hold any number of contacts. Photos are stored inside the file (base64), which is why some .vcf files are large; `--no-photos` drops them.

Kept on vCard to vCard conversion: names, nickname, company and department, job title, phones, emails, addresses, websites, birthday, notes, groups (CATEGORIES), photo, and other properties as they were (social profiles, IM handles, anniversaries, phonetic names, UID). Apple's item labels (`item1.X-ABLabel:_$!<Mobile>!$_`) become phone/email types; custom labels ("Gate code") are kept and written back the same way, and appear as the label in CSV output.

## CSV and Excel

Reading: the delimiter (comma, semicolon, tab, pipe) and encoding (UTF-8, UTF-16, Windows-1252) are detected. A first row with no column names is detected and columns are guessed from their content (emails, phone numbers, then the first text column as the name). Excel `.xlsx`: the first sheet, or `--sheet NAME`; numbers stored as numbers (`1.5551234567E10`) and date serials for birthdays are converted back.

Column styles recognized automatically:
- **Google Contacts CSV** (both the current "First Name / Phone 1 - Label / Phone 1 - Value" and older "Given Name / Phone 1 - Type" exports). Several values in one cell separated by ` ::: ` become several phones or emails.
- **Outlook CSV** ("First Name, Last Name, E-mail Address, Mobile Phone, Business Phone, Business Street..."). Phonetic (Yomi) names are kept.
- **Any spreadsheet**: common names in English and some Spanish, French, German and Portuguese: Name, Full Name, First Name, Last Name, Surname, Phone, Mobile, Cell, WhatsApp, Home Phone, Work Phone, Email, Company, Job Title, Address, City, State, Zip, Country, Birthday, Notes, Website, Groups, Tags...

Columns not recognized go into each contact's notes as `Column: value` (or are dropped with `--unmapped drop`), and are always listed in the report.

### `--map` fields

`--map "Column=field"`, repeatable. The column name is matched ignoring case, spaces and punctuation.

`fn` (full name), `given`, `family`, `additional` (middle), `prefix`, `suffix`, `nickname`, `org`, `department`, `title`, `phone` or `phone:cell|home|work|other|fax`, `email` or `email:home|work`, `url`, `street`, `city`, `region` (state), `postal`, `country`, `bday`, `note`, `categories` (groups), or `skip` to ignore a column.

Columns are never guessed from content when they have a recognized header; an unknown column whose values are all phone numbers or all emails is read as phones or emails (dates like 03/15/2019 are never taken for phone numbers). If no name column is recognized, `info.py` says so: map one (`--map "Member=fn"`).

Names: a full-name column is split into prefix, first, middle, last and suffix (`Dr. Ann Lee`, `John Q. Smith Jr.`, `Ludwig van Beethoven`), and `Garcia, Maria` is read as last, first.

Birthdays: ISO dates, Excel date cells, `17.05.1970`, `May 17, 1970` and slash dates where the day is over 12 are converted. An ambiguous slash date (`5/6/1970`) is kept in the notes as `Birthday: 5/6/1970` rather than guessed. Outlook's empty `0/0/00` and its default values (Unspecified, Normal, False) are ignored. Birthdays without a year are kept: Apple's form in vCard 3.0, `--07-04` in vCard 4.0 and Google CSV, and in Notes for Outlook CSV (which can't store them).

## What a CSV can't hold

Photos, and vCard properties without a column (the report lists them by name) (social profiles, IM handles, custom fields) are left out of CSV output, and the report says how many. Keep the .vcf if you need them. The Outlook CSV has a fixed number of phone, email and address columns: extras go into Notes, and the report says so.

## Phone numbers

`--phone-format e164` writes `+15551234567` style numbers, which match best across iPhone, Android, WhatsApp and Signal. It needs `--country-code` for numbers written without one (1 for US and Canada, 44 for UK, 61 for Australia...). With country code 1, only 10-digit numbers (or 11 starting with 1) are converted. Elsewhere a leading trunk 0 is dropped (`020 7946 0958` with 44 becomes `+442079460958`). Numbers with `00` or `+` already have a country code. Short codes and numbers of the wrong length are left as they were and listed. Extensions are kept as ` ext. 12`.

Excel may turn `+15551234567` into a number when it opens a CSV. Import the CSV into the contacts app directly, or format that column as Text in Excel.

## Encoding

Output is always UTF-8 (CSV with a byte-order mark so Excel shows accents; Google CSV without it). `--fix-encoding` repairs text that was decoded with the wrong encoding at some point (`JosÃ©` back to `José`, `MÃ¼ller` to `Müller`); `info.py` reports how many contacts look affected.

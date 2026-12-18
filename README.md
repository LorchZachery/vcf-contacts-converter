# VCF Contacts Converter: Convert CSV to VCF, Excel to VCF, VCF to CSV, Merge Duplicate Contacts

An open-source **AI agent skill** that converts, merges and cleans contact files. Give your AI assistant a `.vcf`, `.csv` or Excel file and ask in plain words: turn this spreadsheet into contacts for my iPhone, export my contacts to Excel, merge the duplicates, combine these address books, fix the garbled accents, add country codes.

A chat assistant can't reliably retype hundreds of contacts, and pasting your address book into a chat isn't a good idea anyway. This skill gives it **tested Python scripts** that run on your computer, read the real file and report exactly what happened: contacts in and out, duplicates merged, columns it recognized, and anything a format can't hold.

Works with **Claude Code, Claude.ai, ChatGPT, OpenAI Codex, Cursor, GitHub Copilot, Gemini CLI** and any agent that supports the open [Agent Skills](https://agentskills.io) format. The scripts are plain Python 3.9+ with no dependencies, and work offline.

**Guide and FAQ:** [lorchlabs.com/skills/vcf-contacts-converter](https://lorchlabs.com/skills/vcf-contacts-converter)

**Quick install** for Claude Code, Codex, Cursor, GitHub Copilot, Gemini CLI and other agents:

```bash
npx skills add LorchZachery/vcf-contacts-converter
```

The Claude Code plugin, Claude.ai and ChatGPT steps are under [Install](#install).

## Questions it answers

### How do I convert CSV to VCF? How do I convert Excel to VCF?
`convert.py contacts.csv -o contacts.vcf` (or `contacts.xlsx`). It recognizes Google Contacts CSV, Outlook CSV and ordinary spreadsheets with columns like Name, First Name, Last Name, Phone, Mobile, Email, Company, Address and Birthday, in English and several other languages, with comma, semicolon or tab separators and with or without a header row. Excel files are read directly, including phone numbers Excel stored as numbers (`1.5551234567E10`) and birthdays stored as dates. It lists which column became which field; anything it doesn't recognize goes into the contact's notes instead of disappearing, and `--map "Cell #=phone:cell"` fixes a column it guessed wrong.

### How do I import contacts to iPhone from CSV or Excel?
The iPhone can't read CSV or Excel. Convert the file to a vCard (`.vcf`), send that to your phone and tap it: iOS offers **Add All Contacts**. The output is vCard 3.0 in UTF-8, which iPhone, iCloud, Mac Contacts, Google Contacts, Android and Outlook all import.

### How do I import contacts to iPhone from VCF?
Tap the `.vcf` in Mail, Messages or Files and choose **Add All Contacts**, or import it at iCloud.com > Contacts. If names come in garbled or only one contact imports, the file is an old Android vCard 2.1 or one card per file: `convert.py old.vcf -o clean.vcf` rewrites it as one clean vCard 3.0 file. Coming from Android or Google, export a vCard from contacts.google.com first.

### How do I convert VCF to CSV or Excel? How do I export iPhone contacts to Excel?
Export your contacts as a .vcf (iPhone: Contacts > Lists > hold All Contacts > Export; or iCloud.com), then `convert.py contacts.vcf -o contacts.csv`. You get one row per contact with numbered phone, email and address columns, saved as UTF-8 so Excel shows accents correctly. Want to import into Google or Outlook instead? `--to google` or `--to outlook` writes their exact CSV layout.

### How do I merge duplicate contacts?
`dedupe.py contacts.vcf --dry-run` lists every group of duplicates: contacts that share a phone number (compared on digits, so `+1 (555) 123-4567` and `555.123.4567` match) or an email. Then `dedupe.py contacts.vcf -o clean.vcf` merges them: every phone, email, address, website and note is kept, and where two copies disagree (two companies, two birthdays) the other value is saved in the notes and shown in the report. Contacts that share only a name are listed but never merged unless you ask.

### What does merge duplicate contacts mean?
Merging turns several entries for the same person into one contact that keeps every phone, email, address and note. Google Contacts on Android (**Merge & fix**) and the iPhone's duplicates card only see one account; this skill merges across files and shows every group before it changes anything.

### How do I combine several contact files into one?
`dedupe.py old-phone.vcf gmail.csv work.xlsx -o all-contacts.vcf` reads them all, merges the people who appear in more than one, and writes one file.

### Why are the accents in my contacts garbled?
Old Android phones export vCard 2.1 with "quoted-printable" text (`Jos=C3=A9`) that iPhone and Google can mangle, and CSV files saved in the wrong encoding show `JosÃ©` for José. `convert.py` rewrites vCard 2.1 as clean 3.0, and `--fix-encoding` repairs the garbled text. `info.py` tells you which problem you have.

### How do I split a VCF file?
`convert.py big.vcf --split 3000 -o part.vcf` writes files of 3,000 contacts (Google Contacts asks for 3,000 or fewer per import); `--one-per-file` writes one .vcf per person for apps that only import one card at a time.

### How do I add country codes to phone numbers?
`convert.py contacts.vcf --phone-format e164 --country-code 1 -o fixed.vcf` turns `(555) 123-4567` into `+15551234567`, which matches best across phones, WhatsApp and Signal. Numbers it can't convert safely are left as they were and listed.

A free **CSV to VCF converter**, **VCF file editor** and **contact cleanup tool** your AI assistant can run, with no upload.

## Example output

`dedupe.py iphone.vcf old-android.vcf google.csv --dry-run`:

```text
**Dry run:** 1 duplicate group(s) found; nothing written.

|                          | Count |
| Contacts read            | 7     |
| Duplicate groups         | 1     |
| Contacts in those groups | 3     |
| Contacts after merging   | 5     |

1. **Johnny Appleseed** <- Johnny Appleseed (+1 (555) 123-4567, johnny@example.com)
   + John Appleseed (5551234567, john@orchard.example) + Johnny Appleseed (555.123.4567, JOHNNY@orchard.example)
   - Name: kept 'Johnny Appleseed', also called 'John Appleseed'
```

## Install

### Claude Code, Codex, Cursor, GitHub Copilot, Gemini CLI and other agents

```bash
npx skills add LorchZachery/vcf-contacts-converter
```

This uses the open-source [`skills`](https://github.com/vercel-labs/skills) installer (needs Node.js) and asks which agents to install for.

### Claude Code plugin

```text
/plugin marketplace add LorchZachery/vcf-contacts-converter
/plugin install vcf-contacts-converter@vcf-contacts-converter
```

### Claude.ai and the Claude desktop app

1. Download `vcf-contacts-converter.zip` from this repo's [Releases](https://github.com/LorchZachery/vcf-contacts-converter/releases) page.
2. In Claude, open **Customize > Skills** (on some plans and versions this is under **Settings**), choose **Add**, then **Upload skill**, and select the zip.
3. Turn the skill on. Skills need code execution enabled; on Team and Enterprise plans an admin may need to allow uploads.

### ChatGPT

1. Download `vcf-contacts-converter.zip` from [Releases](https://github.com/LorchZachery/vcf-contacts-converter/releases).
2. In ChatGPT, open **Skills** (at the time of writing: **Plugins** in the sidebar, then the **Skills** tab), choose **Add**, then **Upload from your computer**.
3. Skills in ChatGPT are currently available on Business, Enterprise, Healthcare and Edu workspaces, and a workspace admin may need to enable skill uploads. Menu names change; check OpenAI's help center if yours differ.

### Remote MCP server: ChatGPT, Claude and other apps, nothing to install

The same scripts also run as a free remote MCP server. No account, no sign-in:

```text
https://contacts-mcp.lorchlabs.com/mcp
```

- **ChatGPT**: open **Plugins**, choose **+**, then **Add custom MCP server**, paste the URL and pick **No authentication**.
- **Claude**: **Customize > Connectors > Add custom connector**, paste the URL, choose **No sign-in**.
- **Claude Code**: `claude mcp add --transport http vcf-contacts-converter https://contacts-mcp.lorchlabs.com/mcp`
- **Codex**: `codex mcp add vcf-contacts-converter --url https://contacts-mcp.lorchlabs.com/mcp`

Files are processed in memory and deleted when the tool finishes. Setup for VS Code, Cursor and other clients: [lorchlabs.com/mcp](https://lorchlabs.com/mcp).

### Manual install

Copy the `skills/vcf-contacts-converter` folder into your agent's skills folder (for example `~/.claude/skills/` for Claude Code).

## How to use it

Attach or point to your file and just ask, for example:

- "Turn this Excel list of club members into contacts I can add to my iPhone."
- "Export my contacts to a spreadsheet." (with a .vcf from iCloud or Google)
- "I have contacts from my old Android, Gmail and Outlook. Combine them and remove the duplicates."
- "These contacts imported with weird characters in the names. Fix them."
- "Google says my file is too big. Split it."
- "Add +1 to all the phone numbers."

## The scripts

All in `skills/vcf-contacts-converter/scripts/`, Python 3.9+ standard library only, each with `--help`, a markdown report by default and `--json`:

| Script | What it does |
|---|---|
| `info.py` | Inspect files: format, contacts, phones, emails, photos, duplicates, garbled text, unrecognized columns; suggests fixes |
| `convert.py` | Convert between vCard 2.1/3.0/4.0, Google CSV, Outlook CSV, spreadsheet CSV and Excel (read); combine, split, one file per contact, fix encoding, format phone numbers |
| `dedupe.py` | Find and merge duplicate contacts by phone, email and optionally name, across any number of files |

Every script writes a new file and never overwrites its input unless you pass `--overwrite-input`.

Run the tests with `python3 -m pytest -q` from `tests/` (or `python3 -m unittest discover -s tests`). They cover iPhone, Android vCard 2.1 quoted-printable, vCard 4.0, UTF-16 and cut-off files, Google and Outlook CSV, Excel files, headerless and semicolon-separated spreadsheets, garbled-accent repair, phone formatting, merging and a 5,000-contact file.

## FAQ

**Does it upload my contacts anywhere?**
No. The scripts run on your computer (or in your AI tool's sandbox) and make no network requests.

**Does it change my original file?**
No. Each script writes a new file (for example `contacts-merged.vcf`) and refuses to overwrite an input unless told to.

**What gets lost converting VCF to CSV?**
Contact photos and fields a spreadsheet has no column for (social profiles, IM handles). The report counts them; keep the .vcf if you need them. vCard to vCard conversion keeps everything.

**Which vCard version should I use?**
3.0, the default. Every major contacts app imports it. Use `--to vcf4` only if an app asks for vCard 4.0.

**Will merging lose information?**
No. All phones, emails, addresses and notes are combined. When two copies disagree on a single value, the other value is saved in the notes and listed in the report. Always run with `--dry-run` first.

**Does it work with Numbers or old .xls files?**
Save them as .xlsx or .csv first (File > Export To > CSV in Numbers).

## License

[MIT](LICENSE)

More free skills from Lorch Labs: [GPX file fixer (merge, convert and reduce GPX)](https://github.com/LorchZachery/gpx-file-fixer) · [Printable topo map (GPX to PDF map)](https://github.com/LorchZachery/printable-topo-map) · [Backcountry trip planner (hiking time calculator)](https://github.com/LorchZachery/backcountry-trip-planner) · [App store age verification (Texas SB 2420, California AB 1043)](https://github.com/LorchZachery/app-store-age-verification) · [App business review (legal review and launch checklist)](https://github.com/LorchZachery/app-business-review) · [Android developer verification (package name and signing key)](https://github.com/LorchZachery/android-developer-verification)

<sub>Made by Lorch Labs LLC · [lorchlabs.com](https://lorchlabs.com) · [admin@lorchlabs.com](mailto:admin@lorchlabs.com)</sub>

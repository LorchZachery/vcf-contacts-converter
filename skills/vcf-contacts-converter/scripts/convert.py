#!/usr/bin/env python3
"""Convert contact files between vCard (.vcf) and CSV, and from Excel (.xlsx).

Reads vCard 2.1/3.0/4.0 (iPhone, iCloud, Android, Google, Outlook exports), Google Contacts CSV,
Outlook CSV, any spreadsheet with columns like Name / Phone / Email, and .xlsx files.
Writes vCard 3.0 (default for .vcf: imports into iPhone, iCloud, Google, Android and Outlook),
vCard 4.0, Google Contacts CSV, Outlook CSV or a plain spreadsheet CSV that opens in Excel.

Several input files are combined into one output. Use dedupe.py to also merge duplicates.
"""
import argparse
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contactkit as ck  # noqa: E402

FORMATS = {"vcf": ".vcf", "vcf4": ".vcf", "google": ".csv", "outlook": ".csv", "csv": ".csv"}


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+", help=".vcf, .csv or .xlsx files (several are combined)")
    ap.add_argument("-o", "--output", help="Output file. The extension picks .vcf or .csv")
    ap.add_argument("--to", choices=list(FORMATS),
                    help="vcf (vCard 3.0), vcf4 (vCard 4.0), google (Google Contacts CSV), outlook (Outlook CSV), "
                         "csv (plain spreadsheet). Default: from -o, else vcf for spreadsheet input and csv for vCard input")
    ap.add_argument("--map", action="append", metavar="COLUMN=FIELD",
                    help='Map a spreadsheet column to a field, e.g. --map "Cell #=phone:cell" --map "Firm=org". '
                         "Fields: fn, given, family, additional, prefix, suffix, nickname, org, department, title, "
                         "phone[:cell|home|work|other], email[:home|work], url, street, city, region, postal, country, "
                         "bday, note, categories, or skip to ignore the column")
    ap.add_argument("--unmapped", choices=["note", "drop"], default="note",
                    help="Columns that aren't recognized: add 'Column: value' to notes (default) or drop them")
    ap.add_argument("--sheet", help="Worksheet in an .xlsx (default: first)")
    ap.add_argument("--header", choices=["auto", "yes", "no"], default="auto", help="Spreadsheet has a header row?")
    ap.add_argument("--phone-format", choices=["keep", "e164", "digits"], default="keep",
                    help="keep (default), e164 (+15551234567, best for iPhone/WhatsApp matching), digits")
    ap.add_argument("--country-code", help="Country calling code for numbers without one, e.g. 1 (US/Canada), 44 (UK)")
    ap.add_argument("--fix-encoding", action="store_true", help="Repair garbled accents like 'JosÃ©' -> 'José'")
    ap.add_argument("--no-photos", action="store_true", help="Leave contact photos out (smaller file)")
    ap.add_argument("--drop-empty", action="store_true", help="Drop contacts with no phone number and no email")
    ap.add_argument("--split", type=int, metavar="N", help="Write several files of at most N contacts each")
    ap.add_argument("--one-per-file", action="store_true", help="Write one .vcf per contact into a folder (-o FOLDER/ or -o name.vcf for a folder called name)")
    ap.add_argument("--overwrite-input", action="store_true", help="Allow -o to be one of the inputs")
    ap.add_argument("--json", action="store_true", help="JSON output")
    args = ap.parse_args()
    if args.split is not None and args.split < 1:
        ap.error("--split needs a number of contacts of 1 or more")

    contacts, warnings, reps = [], [], []
    for f in args.files:
        cs, rep = ck.read_contacts(f, ck.parse_map(args.map), args.unmapped, args.sheet, args.header)
        contacts += cs
        warnings += rep["warnings"]
        reps.append(rep)
    if not contacts:
        raise ck.ContactError("No contacts found in the input. Run info.py on it to see why.")

    fmt = args.to
    folder_out = None
    if args.one_per_file and args.output and (args.output.endswith(("/", "\\")) or os.path.isdir(args.output)):
        folder_out, args.output = args.output, None
        fmt = fmt or "vcf"
    if not fmt and args.output:
        ext = os.path.splitext(args.output)[1].lower()
        if ext in (".vcf", ".vcard"):
            fmt = "vcf"
        elif ext == ".csv":
            fmt = "csv"
        elif ext == ".xlsx":
            raise ck.ContactError("Writing .xlsx isn't supported. Use -o out.csv; Excel opens it directly.")
    if not fmt:
        fmt = "csv" if all(r["format"].startswith("vCard") for r in reps) else "vcf"
    ext = FORMATS[fmt]
    first = args.files[0]
    suffix = {"vcf": "contacts", "vcf4": "contacts", "google": "google", "outlook": "outlook", "csv": "contacts"}[fmt]
    out = ck.out_path(first, suffix, ext, args.output)
    if os.path.splitext(out)[1].lower() != ext and not args.one_per_file:
        warnings.append(f"Output {out} has a different extension than the {fmt} format ({ext}).")
    ck.check_not_input(out, args.files, args.overwrite_input)

    changes = []
    if args.fix_encoding:
        n = ck.fix_text_encoding(contacts)
        changes.append(f"Repaired garbled accents in {n} contact(s).")
    if args.drop_empty:
        before = len(contacts)
        contacts = [c for c in contacts if c["phones"] or c["emails"]]
        changes.append(f"Dropped {before - len(contacts)} contact(s) with no phone and no email.")
    if args.phone_format != "keep":
        changed, skipped = 0, []
        for c in contacts:
            for p in c["phones"]:
                new, why = ck.format_phone(p["value"], args.phone_format, args.country_code)
                if why:
                    skipped.append(f"{ck.display_name(c) or '(no name)'}: {p['value']} ({why})")
                elif new != p["value"]:
                    p["value"] = new
                    changed += 1
        changes.append(f"Reformatted {changed} phone number(s) as {args.phone_format}.")
        if skipped:
            changes.append(f"Left {len(skipped)} number(s) as they were: " + "; ".join(skipped[:10]) +
                           (f"; ...and {len(skipped) - 10} more" if len(skipped) > 10 else ""))
    for c in contacts:
        ck.fill_names(c)
    nameless = sum(1 for c in contacts if not ck.display_name(c))

    written = []
    if fmt in ("vcf", "vcf4"):
        ver = "4.0" if fmt == "vcf4" else "3.0"
        cards = [ck.write_vcard(c, ver, include_photo=not args.no_photos) for c in contacts]
        if args.one_per_file:
            folder = folder_out or os.path.splitext(out)[0]
            os.makedirs(folder, exist_ok=True)
            used = set()
            for i, (c, card) in enumerate(zip(contacts, cards), 1):
                base = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", ck.display_name(c) or f"contact-{i}").strip(". ")[:80] or f"contact-{i}"
                name, k = base, 2
                while name.lower() in used:
                    name, k = f"{base} ({k})", k + 1
                used.add(name.lower())
                p = os.path.join(folder, name + ".vcf")
                with open(p, "w", encoding="utf-8", newline="") as fh:
                    fh.write(card)
                written.append(p)
        else:
            chunks = [cards[i:i + args.split] for i in range(0, len(cards), args.split)] if args.split else [cards]
            for k, chunk in enumerate(chunks, 1):
                p = out if len(chunks) == 1 else f"{os.path.splitext(out)[0]}-part{k:02d}{ext}"
                with open(p, "w", encoding="utf-8", newline="") as fh:
                    fh.write("".join(chunk))
                written.append(p)
        if not args.no_photos:
            np_ = sum(1 for c in contacts if c["photo"])
            if np_:
                changes.append(f"Kept {np_} contact photo(s).")
        if ver == "3.0" and any(r.get("versions", {}).get("2.1") for r in reps):
            changes.append("Rewrote vCard 2.1 contacts as vCard 3.0 in UTF-8 (fixes garbled accents on import).")
    else:
        if args.one_per_file:
            raise ck.ContactError("--one-per-file only works for .vcf output.")
        dropped_photos = sum(1 for c in contacts if c["photo"])
        dropped_extra = sum(1 for c in contacts if c["extra"])
        chunks = [contacts[i:i + args.split] for i in range(0, len(contacts), args.split)] if args.split else [contacts]
        for k, chunk in enumerate(chunks, 1):
            p = out if len(chunks) == 1 else f"{os.path.splitext(out)[0]}-part{k:02d}{ext}"
            rows = ck.contacts_to_rows(chunk, fmt, warnings)
            ck.write_table(rows, p, bom=fmt != "google")
            written.append(p)
        if dropped_photos:
            warnings.append(f"{dropped_photos} contact photo(s) can't go in a CSV file and were left out.")
        if dropped_extra:
            kinds = set()
            for c in contacts:
                for x in c["extra"]:
                    kinds.add(re.match(r"(?:[A-Za-z0-9-]+\.)?([A-Za-z0-9-]+)", x).group(1).upper())
            kinds -= {"UID", "X-ABLABEL"}
            if kinds:
                warnings.append(f"{dropped_extra} contact(s) had fields CSV has no column for, left out: "
                                + ", ".join(sorted(kinds)[:12]) + ". Keep a .vcf copy if you need them.")
    if nameless:
        warnings.append(f"{nameless} contact(s) have no name, phone or email.")

    label = {"vcf": "vCard 3.0", "vcf4": "vCard 4.0", "google": "Google Contacts CSV",
             "outlook": "Outlook CSV", "csv": "spreadsheet CSV (UTF-8, opens in Excel)"}[fmt]
    data = {"inputs": [{"file": r["file"], "format": r["format"], "contacts": r["contacts"]} for r in reps],
            "contacts_written": len(contacts), "format": label, "outputs": written,
            "phones": sum(len(c["phones"]) for c in contacts), "emails": sum(len(c["emails"]) for c in contacts),
            "changes": changes, "warnings": warnings}
    if args.json:
        ck.emit("", data, True)
        return 0
    lines = [f"**Done:** {len(contacts)} contacts written as {label}.\n"]
    rows = [[os.path.basename(r["file"]), r["format"], r["contacts"]] for r in reps]
    lines.append(ck.md_table(["Input", "Format", "Contacts"], rows))
    lines.append("")
    lines.append(ck.md_table(["Output", "Contacts"], [["Contacts", len(contacts)],
                                                       ["Phone numbers", data["phones"]],
                                                       ["Emails", data["emails"]]]))
    if changes:
        lines.append("\n" + "\n".join(f"- {c}" for c in changes))
    if warnings:
        lines.append("\n### Warnings\n" + "\n".join(f"- {w}" for w in warnings))
    lines.append("\nOutput: " + (", ".join(f"`{p}`" for p in written[:10]) +
                                  (f" and {len(written) - 10} more" if len(written) > 10 else "")))
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ck.run(main)

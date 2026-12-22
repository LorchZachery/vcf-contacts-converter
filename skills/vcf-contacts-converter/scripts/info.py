#!/usr/bin/env python3
"""Inspect contact files (vCard .vcf, CSV, Excel .xlsx) before converting or merging them.

Reports the format, how many contacts, what fields they have, problems (garbled accents,
old vCard 2.1, contacts with no name or no phone/email, cut-off files, unrecognized columns),
how many duplicates there are, and the command that fixes each problem.
"""
import argparse
import os
import shlex
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contactkit as ck  # noqa: E402
from dedupe import find_groups  # noqa: E402


def summarize(path, args):
    contacts, rep = ck.read_contacts(path, ck.parse_map(args.map), sheet=args.sheet, header=args.header)
    s = {
        "file": path,
        "format": rep.get("format"),
        "contacts": len(contacts),
        "with_phone": sum(1 for c in contacts if c["phones"]),
        "with_email": sum(1 for c in contacts if c["emails"]),
        "with_address": sum(1 for c in contacts if c["addresses"]),
        "with_birthday": sum(1 for c in contacts if c["bday"]),
        "with_photo": sum(1 for c in contacts if c["photo"]),
        "with_note": sum(1 for c in contacts if c["note"]),
        "no_name": sum(1 for c in contacts if not (c["fn"].strip() or any(c["n"].values()))),
        "no_phone_or_email": sum(1 for c in contacts if not c["phones"] and not c["emails"]),
        "phones": sum(len(c["phones"]) for c in contacts),
        "emails": sum(len(c["emails"]) for c in contacts),
        "garbled_text": rep.get("mojibake", 0),
        "warnings": rep["warnings"],
    }
    for k in ("versions", "quoted_printable", "columns_mapped", "columns_unmapped", "rows", "table_kind", "sheets"):
        if k in rep:
            s[k] = rep[k]
    return contacts, s


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="*", help=".vcf, .csv or .xlsx files")
    ap.add_argument("--map", action="append", metavar="COLUMN=FIELD",
                    help='Map a spreadsheet column, e.g. --map "Cell #=phone:cell" (repeatable)')
    ap.add_argument("--sheet", help="Worksheet name in an .xlsx (default: the first)")
    ap.add_argument("--header", choices=["auto", "yes", "no"], default="auto",
                    help="Does the spreadsheet's first row hold column names? (default: auto)")
    ap.add_argument("--samples", type=int, default=5, help="How many example contacts to list (default 5)")
    ap.add_argument("--json", action="store_true", help="JSON output")
    args = ap.parse_args()
    if not args.files:
        import find_files
        return find_files.main(["--json"] if args.json else [])

    files, all_contacts = [], []
    for p in args.files:
        cs, s = summarize(p, args)
        files.append(s)
        all_contacts += cs
    groups, possible = find_groups(all_contacts, match=("phone", "email"))
    dup_contacts = sum(len(g) for g in groups)
    issues, fixes = [], []
    for s in files:
        name = os.path.basename(s["file"])
        for w in s["warnings"]:
            issues.append(w)
        v = s.get("versions", {})
        if "2.1" in v:
            issues.append(f"{name}: {v['2.1']} contact(s) are old vCard 2.1"
                          + (f" with quoted-printable text ({s['quoted_printable']} fields)" if s.get("quoted_printable") else "")
                          + ". iPhone, iCloud and Google can garble accents and line breaks in these.")
            fixes.append(f"`python3 scripts/convert.py {shlex.quote(s['file'])} -o {shlex.quote(os.path.splitext(s['file'])[0] + '-fixed.vcf')}` (rewrites as vCard 3.0, UTF-8)")
        if s["garbled_text"]:
            issues.append(f"{name}: {s['garbled_text']} contact(s) have garbled accents (like 'JosÃ©' for 'José').")
            fixes.append(f"`python3 scripts/convert.py {shlex.quote(s['file'])} --fix-encoding -o {shlex.quote(os.path.splitext(s['file'])[0] + '-fixed.vcf')}`")
        if s["no_name"]:
            issues.append(f"{name}: {s['no_name']} contact(s) have no name (they'll show as a number or email).")
        if s["no_phone_or_email"]:
            issues.append(f"{name}: {s['no_phone_or_email']} contact(s) have no phone number and no email.")
        if s.get("columns_mapped") is not None and not any(
                x.split(" -> ")[1].split(" ")[0] in ("fn", "given", "family") for x in s["columns_mapped"]):
            issues.append(f"{name}: no name column recognized. Tell the converter which column holds names, "
                          "e.g. --map \"Member=fn\" (or First/Last: =given, =family).")
        if s["contacts"] > 3000:
            issues.append(f"{name}: {s['contacts']} contacts. Google Contacts asks for files of 3,000 or fewer per import.")
            fixes.append(f"`python3 scripts/convert.py {shlex.quote(s['file'])} --split 3000 -o {shlex.quote(os.path.splitext(s['file'])[0] + '-part.vcf')}`")
    if groups:
        issues.append(f"{len(groups)} group(s) of duplicates ({dup_contacts} contacts share a phone number or email).")
        fixes.append("`python3 scripts/dedupe.py " + " ".join(shlex.quote(f) for f in args.files) + " --dry-run` to review, then without --dry-run to merge")
    if possible:
        issues.append(f"{len(possible)} more group(s) share only a name (not merged unless you ask: --match name).")
    if len(files) > 1:
        fixes.append("`python3 scripts/dedupe.py " + " ".join(shlex.quote(f) for f in args.files) + f" -o {shlex.quote(os.path.join(os.path.dirname(args.files[0]), 'all-contacts.vcf'))}` combines the files and merges duplicates")

    samples = []
    for c in all_contacts[:args.samples]:
        samples.append([ck.display_name(c) or "(no name)", ", ".join(p["value"] for p in c["phones"][:2]),
                        ", ".join(e["value"] for e in c["emails"][:2]), c["org"]])
    data = {"files": files, "total_contacts": len(all_contacts), "duplicate_groups": len(groups),
            "contacts_in_duplicate_groups": dup_contacts, "same_name_only_groups": len(possible),
            "issues": issues, "suggested_fixes": fixes, "samples": samples}
    if args.json:
        ck.emit("", data, True)
        return 0

    out = []
    for s in files:
        out.append(f"## {os.path.basename(s['file'])}\n")
        rows = [["Format", s["format"]], ["Contacts", s["contacts"]],
                ["With phone", s["with_phone"]], ["With email", s["with_email"]],
                ["With address", s["with_address"]], ["With birthday", s["with_birthday"]],
                ["With photo", s["with_photo"]], ["With notes", s["with_note"]],
                ["Phone numbers / emails in total", f"{s['phones']} / {s['emails']}"]]
        out.append(ck.md_table(["", ""], rows))
        if s.get("columns_mapped"):
            out.append("\nColumns read: " + "; ".join(s["columns_mapped"]))
        if s.get("columns_unmapped"):
            out.append("\nColumns not recognized: " + ", ".join(s["columns_unmapped"]))
        out.append("")
    if len(files) > 1:
        out.append(f"**Total: {len(all_contacts)} contacts in {len(files)} files.**\n")
    out.append("### Issues found\n")
    out.append("\n".join(f"- {i}" for i in issues) if issues else "- None.")
    if fixes:
        out.append("\n### Suggested fixes\n")
        out.append("\n".join(f"- {f}" for f in fixes))
    if samples:
        out.append("\n### First contacts\n")
        out.append(ck.md_table(["Name", "Phone", "Email", "Company"], samples))
    print("\n".join(out))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ck.run(main)

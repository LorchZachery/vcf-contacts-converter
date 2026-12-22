#!/usr/bin/env python3
"""Find and merge duplicate contacts in one or more contact files (.vcf, .csv, .xlsx).

Two contacts are duplicates when they share a phone number (compared on the last 10 digits,
so +1 (555) 123-4567 and 555.123.4567 match) or an email address (case-insensitive).
Contacts that share only a name are listed but not merged unless you add --match name.
Merged contacts keep every phone, email, address, website, group and note; when two
contacts disagree on a single-value field (company, job title, birthday) the contact with the
most complete name wins and the other value is added to the notes and listed in the report.
A number shared by a household or office merges those people: check groups flagged
"different names" and rerun with --ignore-phone NUMBER to stop that number from matching.

Writes a new file (default: <first input>-merged.<ext>); never changes the inputs.
"""
import argparse
import copy
import os
import re
import sys
import unicodedata

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import contactkit as ck  # noqa: E402


def name_key(c):
    n = ck.display_name(c) if (c["fn"] or any(c["n"].values())) else ""
    n = unicodedata.normalize("NFKD", n)
    n = "".join(ch for ch in n if not unicodedata.combining(ch)).lower()
    toks = sorted(t for t in re.split(r"[^a-z0-9]+", n) if t)
    return " ".join(toks) if toks else ""


def find_groups(contacts, match=("phone", "email"), ignore_phones=()):
    """Return (groups, name_only_groups): lists of lists of contact indexes."""
    parent = list(range(len(contacts)))

    def find(x):
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x

    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[max(ra, rb)] = min(ra, rb)

    seen = {}
    for i, c in enumerate(contacts):
        keys = []
        if "phone" in match:
            keys += [("p", ck.phone_key(p["value"])) for p in c["phones"]
                     if ck.phone_key(p["value"]) not in ignore_phones]
        if "email" in match:
            keys += [("e", e["value"].strip().lower()) for e in c["emails"]]
        if "name" in match:
            nk = name_key(c)
            if nk:
                keys.append(("n", nk))
        for k in keys:
            if not k[1]:
                continue
            if k in seen:
                union(i, seen[k])
            else:
                seen[k] = i
    buckets = {}
    for i in range(len(contacts)):
        buckets.setdefault(find(i), []).append(i)
    groups = [g for g in buckets.values() if len(g) > 1]
    groups.sort(key=lambda g: g[0])
    # same name, different groups
    by_name = {}
    for root, g in buckets.items():
        nk = name_key(contacts[g[0]])
        if nk:
            by_name.setdefault(nk, []).append(g)
    possible = []
    if "name" not in match:
        for nk, gs in by_name.items():
            if len(gs) > 1:
                possible.append(sorted(i for g in gs for i in g))
    possible.sort(key=lambda g: g[0])
    return groups, possible


def _name_score(c):
    n = c["n"]
    return (sum(1 for v in n.values() if v), len(c["fn"]))


def merge_group(cs):
    """Merge a list of contacts. Returns (merged, conflicts)."""
    base_i = max(range(len(cs)), key=lambda i: (_name_score(cs[i]), -i))
    m = copy.deepcopy(cs[base_i])
    conflicts = []
    others = [c for i, c in enumerate(cs) if i != base_i]
    pk = {ck.phone_key(p["value"]) or p["value"]: p for p in m["phones"]}
    ek = {e["value"].strip().lower(): e for e in m["emails"]}
    ak = {ck.format_address(a).lower(): a for a in m["addresses"]}
    uk = {u["value"].rstrip("/").lower(): u for u in m["urls"]}
    for c in others:
        for p in c["phones"]:
            k = ck.phone_key(p["value"]) or p["value"]
            if k in pk:
                for t in p["types"]:
                    if t not in pk[k]["types"]:
                        pk[k]["types"].append(t)
            else:
                np = copy.deepcopy(p)
                pk[k] = np
                m["phones"].append(np)
        for e in c["emails"]:
            k = e["value"].strip().lower()
            if k in ek:
                for t in e["types"]:
                    if t not in ek[k]["types"]:
                        ek[k]["types"].append(t)
            if k not in ek:
                ne = copy.deepcopy(e)
                ek[k] = ne
                m["emails"].append(ne)
        for a in c["addresses"]:
            k = ck.format_address(a).lower()
            if k not in ak:
                ak[k] = a
                m["addresses"].append(copy.deepcopy(a))
        for u in c["urls"]:
            k = u["value"].rstrip("/").lower()
            if k not in uk:
                uk[k] = u
                m["urls"].append(copy.deepcopy(u))
        for g in c["categories"]:
            if g not in m["categories"]:
                m["categories"].append(g)
        for f, label in (("org", "Company"), ("title", "Job title"), ("department", "Department"),
                         ("bday", "Birthday"), ("nickname", "Nickname")):
            if c[f] and not m[f]:
                m[f] = c[f]
            elif c[f] and m[f] and c[f].strip().lower() != m[f].strip().lower():
                conflicts.append(f"{label}: kept '{m[f]}', also had '{c[f]}' (added to notes)")
                m["note"] = (m["note"] + "\n" if m["note"] else "") + f"Other {label.lower()}: {c[f]}"
        if c["note"] and c["note"] not in m["note"]:
            m["note"] = (m["note"] + "\n" if m["note"] else "") + c["note"]
        if c["photo"] and not m["photo"]:
            m["photo"] = c["photo"]
        ck.merge_extra(m["extra"], c["extra"])
        other_name = ck.display_name(c)
        if other_name and name_key(c) and name_key(c) != name_key(m):
            conflicts.append(f"Name: kept '{ck.display_name(m)}', also called '{other_name}'")
    m["source"] = " + ".join(c["source"] for c in cs)
    return m, conflicts


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+", help="Contact files (.vcf, .csv, .xlsx); several are combined first")
    ap.add_argument("-o", "--output", help="Output file; the extension picks the format (.vcf or .csv)")
    ap.add_argument("--to", choices=["vcf", "vcf4", "google", "outlook", "csv"],
                    help="Output format (default: same kind as the first input; .csv input -> same CSV style)")
    ap.add_argument("--match", default="phone,email",
                    help="What makes two contacts the same: any of phone, email, name (default phone,email)")
    ap.add_argument("--ignore-phone", action="append", metavar="NUMBER", default=[],
                    help="Don't match on this number (a shared home or office line); repeatable")
    ap.add_argument("--dry-run", action="store_true", help="Only report the duplicate groups; write nothing")
    ap.add_argument("--map", action="append", metavar="COLUMN=FIELD", help="Map a spreadsheet column (see convert.py)")
    ap.add_argument("--no-photos", action="store_true", help="Leave contact photos out of the output")
    ap.add_argument("--overwrite-input", action="store_true", help="Allow -o to be one of the input files")
    ap.add_argument("--show", type=int, default=30, help="Groups listed in the report (default 30, 0 = all)")
    ap.add_argument("--json", action="store_true", help="JSON output")
    args = ap.parse_args()

    match = tuple(x.strip() for x in args.match.split(",") if x.strip())
    bad = [x for x in match if x not in ("phone", "email", "name")]
    if bad:
        raise ck.ContactError(f"--match accepts phone, email, name; got {', '.join(bad)}")
    contacts, warnings, kinds = [], [], []
    for f in args.files:
        cs, rep = ck.read_contacts(f, ck.parse_map(args.map))
        contacts += cs
        warnings += rep["warnings"]
        kinds.append(rep.get("table_kind", "vcf"))
    if not contacts:
        raise ck.ContactError("No contacts found in the input.")
    ignore = {ck.phone_key(x) for x in args.ignore_phone if ck.phone_key(x)}
    groups, possible = find_groups(contacts, match, ignore)
    in_group = {i for g in groups for i in g}
    merged_out, report_groups = [], []
    first_of = {g[0]: g for g in groups}
    for i, c in enumerate(contacts):
        if i in first_of:
            g = first_of[i]
            m, conflicts = merge_group([contacts[j] for j in g])
            merged_out.append(m)
            names = {name_key(contacts[j]) for j in g if name_key(contacts[j])}
            report_groups.append({"merged_into": ck.display_name(m), "different_names": len(names) > 1,
                                  "contacts": [{"name": ck.display_name(contacts[j]) or "(no name)",
                                                "source": contacts[j]["source"],
                                                "phones": [p["value"] for p in contacts[j]["phones"]],
                                                "emails": [e["value"] for e in contacts[j]["emails"]]} for j in g],
                                  "result_phones": [p["value"] for p in m["phones"]],
                                  "result_emails": [e["value"] for e in m["emails"]],
                                  "conflicts": conflicts})
        elif i not in in_group:
            merged_out.append(c)

    fmt = args.to
    out = None
    if not args.dry_run:
        first = args.files[0]
        if args.output:
            ext = os.path.splitext(args.output)[1].lower()
            if not fmt:
                fmt = "vcf" if ext in (".vcf", ".vcard") else {"google": "google", "outlook": "outlook"}.get(kinds[0], "csv")
        elif not fmt:
            fmt = "vcf" if kinds[0] == "vcf" else {"google": "google", "outlook": "outlook"}.get(kinds[0], "csv")
        ext = ".vcf" if fmt in ("vcf", "vcf4") else ".csv"
        out = ck.out_path(first, "merged", ext, args.output)
        ck.check_not_input(out, args.files, args.overwrite_input)
        if fmt in ("vcf", "vcf4"):
            ver = "4.0" if fmt == "vcf4" else "3.0"
            with open(out, "w", encoding="utf-8", newline="") as fh:
                for c in merged_out:
                    fh.write(ck.write_vcard(c, ver, include_photo=not args.no_photos))
        else:
            rows = ck.contacts_to_rows(merged_out, fmt, warnings)
            ck.write_table(rows, out, bom=fmt != "google")
            if any(c["photo"] for c in merged_out):
                warnings.append("Contact photos can't go in a CSV file; they were left out.")

    data = {"input_contacts": len(contacts), "duplicate_groups": len(groups),
            "contacts_merged": len(in_group), "output_contacts": len(merged_out), "match": list(match),
            "groups": report_groups,
            "same_name_not_merged": [[{"name": ck.display_name(contacts[j]), "source": contacts[j]["source"],
                                       "phones": [p["value"] for p in contacts[j]["phones"]],
                                       "emails": [e["value"] for e in contacts[j]["emails"]]} for j in g]
                                     for g in possible],
            "output": out, "format": fmt, "warnings": warnings, "dry_run": args.dry_run}
    if args.json:
        ck.emit("", data, True)
        return 0
    lines = []
    if args.dry_run:
        lines.append(f"**Dry run:** {len(groups)} duplicate group(s) found; nothing written.\n")
    else:
        lines.append(f"**Done:** wrote {len(merged_out)} contacts to `{out}`.\n")
    lines.append(ck.md_table(["", "Count"], [["Contacts read", len(contacts)],
                                              ["Duplicate groups", len(groups)],
                                              ["Contacts in those groups", len(in_group)],
                                              ["Contacts after merging", len(merged_out)]]))
    lines.append(f"\nMatched on: {', '.join(match)}.")
    show = report_groups if args.show == 0 else report_groups[:args.show]
    if show:
        lines.append("\n### Merged groups\n")
        for k, g in enumerate(show, 1):
            parts = []
            for c in g["contacts"]:
                det = ", ".join(c["phones"][:3] + c["emails"][:3])
                parts.append(f"{c['name']} ({det})" if det else c["name"])
            flag = " (different names: a shared number? check)" if g["different_names"] else ""
            lines.append(f"{k}. **{g['merged_into']}**{flag} <- " + " + ".join(parts))
            for cf in g["conflicts"]:
                lines.append(f"   - {cf}")
        if len(report_groups) > len(show):
            lines.append(f"\n...and {len(report_groups) - len(show)} more (use --show 0 or --json for all).")
    diff = [g for g in report_groups if g["different_names"]]
    if diff:
        lines.append(f"\n**{len(diff)} group(s) join contacts with different names.** Usually a nickname or a typo, "
                     "but a shared home or office number merges different people. Check them; to keep a number "
                     "from matching, rerun with `--ignore-phone \"NUMBER\"`.")
    if data["same_name_not_merged"]:
        lines.append("\n### Same name, no shared phone or email (not merged)\n")
        for g in data["same_name_not_merged"][:20]:
            lines.append("- " + " / ".join(f"{c['name']} ({', '.join(c['phones'][:2] + c['emails'][:2]) or 'no phone/email'})" for c in g))
        lines.append("\nIf these are the same people, run again with `--match phone,email,name`.")
    if warnings:
        lines.append("\n### Warnings\n")
        lines.append("\n".join(f"- {w}" for w in warnings))
    print("\n".join(lines))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):  # Windows pipes default to cp1252, which can't print emoji
        if hasattr(_s, "reconfigure"):
            _s.reconfigure(encoding="utf-8", errors="replace")
    ck.run(main)

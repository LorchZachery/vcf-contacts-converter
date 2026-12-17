import csv
import os
import tempfile
import unittest

from helpers import fx, run, run_json
import contactkit as ck


class Convert(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = self.tmp.name

    def tearDown(self):
        self.tmp.cleanup()

    def test_vcf_roundtrip_keeps_everything(self):
        out = os.path.join(self.d, "o.vcf")
        run("convert.py", fx("iphone.vcf"), "-o", out)
        a, _ = ck.read_contacts(fx("iphone.vcf"))
        b, rep = ck.read_contacts(out)
        self.assertEqual(rep["versions"], {"3.0": 2})
        for x, y in zip(a, b):
            for k in ("fn", "n", "org", "department", "title", "emails", "addresses", "urls", "bday", "note", "photo"):
                self.assertEqual(x[k], y[k], k)
            self.assertEqual([p["value"] for p in x["phones"]], [p["value"] for p in y["phones"]])
        with open(out, encoding="utf-8", newline="") as f:
            text = f.read()
        self.assertTrue(all(len(line.encode()) <= 75 for line in text.split("\r\n")))
        self.assertIn("X-SOCIALPROFILE", text)

    def test_vcard4_output(self):
        out = os.path.join(self.d, "o.vcf")
        run("convert.py", fx("iphone.vcf"), "--to", "vcf4", "-o", out)
        b, rep = ck.read_contacts(out)
        self.assertEqual(rep["versions"], {"4.0": 2})
        self.assertTrue(b[0]["photo"]["value"].startswith("data:image/jpeg;base64,"))

    def test_spreadsheet_to_vcf_default(self):
        data = run_json("convert.py", fx("contacts.xlsx"), "-o", os.path.join(self.d, "x.vcf"))
        self.assertEqual(data["contacts_written"], 3)
        self.assertEqual(data["format"], "vCard 3.0")

    def test_google_csv_roundtrip(self):
        out = os.path.join(self.d, "g.csv")
        run("convert.py", fx("iphone.vcf"), fx("google.csv"), "--to", "google", "-o", out)
        b, rep = ck.read_contacts(out)
        self.assertEqual(rep["table_kind"], "google")
        self.assertEqual(len(b), 4)
        self.assertEqual(b[0]["phones"][0]["types"], ["cell"])
        self.assertEqual(b[0]["addresses"][0]["street"], "12 Main St\nApt 4")
        self.assertEqual(b[3]["categories"], [])
        with open(out, "rb") as f:
            self.assertFalse(f.read(3) == b"\xef\xbb\xbf")

    def test_outlook_csv_output(self):
        out = os.path.join(self.d, "o.csv")
        run("convert.py", fx("google.csv"), "--to", "outlook", "-o", out)
        with open(out, encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual(rows[0]["Mobile Phone"], "555.123.4567")
        self.assertEqual(rows[0]["Business Phone"], "+1 555 222 3333")
        self.assertEqual(rows[0]["Business Phone 2"], "+1 555 222 4444")
        self.assertEqual(rows[0]["E-mail Address"], "johnny@example.com")
        b, rep = ck.read_contacts(out)
        self.assertEqual(rep["table_kind"], "outlook")

    def test_csv_output_reports_dropped_photo(self):
        data = run_json("convert.py", fx("iphone.vcf"), "-o", os.path.join(self.d, "p.csv"))
        self.assertTrue(any("photo" in w for w in data["warnings"]))
        self.assertTrue(any("X-SOCIALPROFILE" in w for w in data["warnings"]))

    def test_split_and_one_per_file(self):
        base = os.path.join(self.d, "s.vcf")
        data = run_json("convert.py", fx("iphone.vcf"), fx("android21.vcf"), "--split", "2", "-o", base)
        self.assertEqual(len(data["outputs"]), 3)
        self.assertTrue(data["outputs"][0].endswith("s-part01.vcf"))
        data = run_json("convert.py", fx("iphone.vcf"), "--one-per-file", "-o", os.path.join(self.d, "each.vcf"))
        self.assertEqual(sorted(os.path.basename(p) for p in data["outputs"]),
                         ["Dr. Zoë Müller.vcf", "Johnny Appleseed.vcf"])

    def test_phone_format_and_fix_encoding(self):
        out = os.path.join(self.d, "f.vcf")
        data = run_json("convert.py", fx("spanish-semicolon.csv"), "--fix-encoding", "--phone-format", "e164",
                        "--country-code", "34", "-o", out)
        self.assertIn("Repaired garbled accents in 1 contact(s).", data["changes"])
        b, _ = ck.read_contacts(out)
        self.assertEqual(b[0]["fn"], "José Pérez")
        self.assertEqual(b[0]["phones"][0]["value"], "+34612345678")

    def test_refuses_to_overwrite_input(self):
        p = run("convert.py", fx("iphone.vcf"), "-o", fx("iphone.vcf"), check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("Refusing to overwrite", p.stderr)

    def test_missing_file(self):
        p = run("convert.py", "nope.vcf", check=False)
        self.assertEqual(p.returncode, 1)
        self.assertIn("File not found", p.stderr)

    def test_help(self):
        for s in ("info.py", "convert.py", "dedupe.py"):
            self.assertIn("usage", run(s, "--help").stdout)


class Regressions(unittest.TestCase):
    """Problems found by a fresh-agent test round."""
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = self.tmp.name

    def tearDown(self):
        self.tmp.cleanup()

    def w(self, name, text, enc="utf-8"):
        p = os.path.join(self.d, name)
        with open(p, "w", encoding=enc, newline="") as f:
            f.write(text)
        return p

    def test_own_csv_reads_back_without_loss(self):
        csvp = os.path.join(self.d, "x.csv")
        run("convert.py", fx("iphone.vcf"), fx("google.csv"), "-o", csvp)
        back, rep = ck.read_contacts(csvp)
        orig, _ = ck.read_contacts(fx("iphone.vcf"))
        g, _ = ck.read_contacts(fx("google.csv"))
        orig += g
        self.assertEqual(rep["table_kind"], "generic")
        self.assertEqual(rep["columns_unmapped"], [])
        for a, b in zip(orig, back):
            self.assertEqual([p["value"] for p in a["phones"]], [p["value"] for p in b["phones"]])
            self.assertEqual([e["value"] for e in a["emails"]], [e["value"] for e in b["emails"]])
            self.assertEqual(a["department"], b["department"])
            self.assertEqual(len(a["addresses"]), len(b["addresses"]))
        self.assertEqual(back[0]["phones"][0]["types"], ["cell"])

    def test_date_column_is_not_a_phone_and_no_name_hint(self):
        p = self.w("club.csv", "Member;Cell #;E-mail;Joined\r\nMüller, Zoë;+49 151 2345678;zoe@example.de;03/15/2019\r\n"
                   "Ann Lee;+1 303 555 0142;ann@example.com;03/15/2019\r\n", "cp1252")
        cs, rep = ck.read_contacts(p)
        self.assertEqual(sum(len(c["phones"]) for c in cs), 2)
        self.assertEqual(cs[0]["fn"], "Müller, Zoë")
        data = run_json("dedupe.py", p, "--dry-run")
        self.assertEqual(data["duplicate_groups"], 0)
        out = os.path.join(self.d, "club.vcf")
        run("convert.py", p, "--map", "Joined=skip", "-o", out)
        b, _ = ck.read_contacts(out)
        self.assertEqual((b[0]["n"]["family"], b[0]["n"]["given"], b[0]["fn"]), ("Müller", "Zoë", "Zoë Müller"))
        self.assertEqual(b[0]["note"], "")

    def test_outlook_defaults_and_birthday(self):
        p = self.w("ol.csv", "First Name,Last Name,Mobile Phone,E-mail Address,Birthday,Anniversary,Gender,Priority,Private,Sensitivity\r\n"
                   "Pat,Kim,(206) 555-0100,pat@example.com,5/17/1970,0/0/00,Unspecified,Normal,False,Normal\r\n"
                   "Lee,Ray,(206) 555-0199,,0/0/00,0/0/00,Unspecified,Normal,False,Normal\r\n")
        cs, _ = ck.read_contacts(p)
        self.assertEqual(cs[0]["bday"], "1970-05-17")
        self.assertEqual(cs[0]["note"], "")
        self.assertEqual(cs[1]["bday"], "")

    def test_apple_yearless_birthday_and_custom_label_roundtrip(self):
        p = self.w("a.vcf", "BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Seán O'Brien\r\nBDAY;X-APPLE-OMIT-YEAR=1604:1604-07-04\r\n"
                   "item1.TEL:555-0100 1234\r\nitem1.X-ABLabel:Gate code / Grandma's\r\nEND:VCARD\r\n")
        cs, _ = ck.read_contacts(p)
        self.assertEqual(cs[0]["bday"], "--07-04")
        out = os.path.join(self.d, "o.vcf")
        out2 = os.path.join(self.d, "o2.vcf")
        run("convert.py", p, "-o", out)
        run("convert.py", out, "-o", out2)
        with open(out2, encoding="utf-8") as f:
            text = f.read()
        self.assertIn("BDAY;X-APPLE-OMIT-YEAR=1604:1604-07-04", text)
        self.assertIn("X-ABLabel:Gate code / Grandma's", text)
        self.assertNotIn("X-X-", text)
        g = os.path.join(self.d, "g.csv")
        run("convert.py", p, "--to", "google", "-o", g)
        with open(g, encoding="utf-8") as f:
            text = f.read()
        self.assertIn("--07-04", text)
        self.assertIn("Gate code / Grandma's", text)

    def test_shared_landline_flag_and_ignore(self):
        p = self.w("h.csv", "Name,Phone,Email\nTom Wilson,303 555 0100,tom@example.com\nLinda Wilson,303 555 0100,linda@example.com\n")
        data = run_json("dedupe.py", p, "--dry-run")
        self.assertTrue(data["groups"][0]["different_names"])
        data = run_json("dedupe.py", p, "--dry-run", "--ignore-phone", "(303) 555-0100")
        self.assertEqual(data["duplicate_groups"], 0)

    def test_two_numbers_in_one_cell(self):
        p = self.w("t.csv", "Name,Phone\nAl,(212) 555-0190 / (212) 555-0191\n")
        cs, _ = ck.read_contacts(p)
        self.assertEqual(len(cs[0]["phones"]), 2)

    def test_one_per_file_into_folder(self):
        folder = os.path.join(self.d, "single") + os.sep
        data = run_json("convert.py", fx("iphone.vcf"), "--one-per-file", "-o", folder)
        self.assertEqual(len(data["outputs"]), 2)
        self.assertTrue(all(o.startswith(folder) for o in data["outputs"]))

    def test_v21_photo_params(self):
        p = self.w("p.vcf", "BEGIN:VCARD\r\nVERSION:2.1\r\nFN:Piotr\r\nPHOTO;ENCODING=BASE64;JPEG:/9j/4AAQ\r\n\r\nEND:VCARD\r\n")
        out = os.path.join(self.d, "p3.vcf")
        run("convert.py", p, "-o", out)
        with open(out, encoding="utf-8") as f:
            self.assertIn("PHOTO;ENCODING=b;TYPE=JPEG:/9j/4AAQ", f.read())

    def test_suggested_commands_quote_paths(self):
        p = self.w("Club Members.csv", "Name,Phone\nA,303 555 0100\nB,303 555 0100\n")
        data = run_json("info.py", p)
        self.assertTrue(any("'" + p + "'" in f for f in data["suggested_fixes"]))


class Dedupe(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = self.tmp.name

    def tearDown(self):
        self.tmp.cleanup()

    def test_merges_by_phone_and_email(self):
        out = os.path.join(self.d, "m.vcf")
        data = run_json("dedupe.py", fx("iphone.vcf"), fx("android21.vcf"), fx("google.csv"), fx("contacts.xlsx"),
                        "-o", out)
        self.assertEqual(data["input_contacts"], 10)
        self.assertEqual(data["duplicate_groups"], 2)
        self.assertEqual(data["output_contacts"], 7)
        g = data["groups"][0]
        self.assertEqual(g["merged_into"], "Johnny Appleseed")
        self.assertEqual(len(g["contacts"]), 3)
        self.assertEqual(len(g["result_phones"]), 4)  # 123-4567 once, home, two work numbers
        self.assertTrue(any("John Appleseed" in c for c in g["conflicts"]))
        b, _ = ck.read_contacts(out)
        self.assertEqual(len(b), 7)
        self.assertEqual(b[0]["org"], "Orchard Co.")
        self.assertIsNotNone(b[0]["photo"])

    def test_dry_run_writes_nothing(self):
        data = run_json("dedupe.py", fx("contacts.xlsx"), "--dry-run")
        self.assertIsNone(data["output"])
        self.assertEqual(data["duplicate_groups"], 1)

    def test_same_name_only_listed_unless_asked(self):
        p = os.path.join(self.d, "n.csv")
        with open(p, "w", encoding="utf-8") as f:
            f.write("Name,Phone\nChris Park,555 010 0001\nPark Chris,555 010 0002\nChris Park,555 010 0001\n")
        data = run_json("dedupe.py", p, "--dry-run")
        self.assertEqual(data["duplicate_groups"], 1)
        self.assertEqual(len(data["same_name_not_merged"]), 1)
        data = run_json("dedupe.py", p, "--dry-run", "--match", "phone,email,name")
        self.assertEqual(data["output_contacts"], 1)

    def test_conflicting_company_goes_to_notes(self):
        p = os.path.join(self.d, "c.csv")
        with open(p, "w", encoding="utf-8") as f:
            f.write("Name,Email,Company\nDana Fox,dana@example.com,Acme\nDana Fox,DANA@example.com,Globex\n")
        out = os.path.join(self.d, "c-out.csv")
        data = run_json("dedupe.py", p, "-o", out)
        self.assertEqual(data["output_contacts"], 1)
        self.assertIn("Company: kept 'Acme', also had 'Globex' (added to notes)", data["groups"][0]["conflicts"])
        b, _ = ck.read_contacts(out)
        self.assertIn("Other company: Globex", b[0]["note"])

    def test_csv_input_keeps_csv_style(self):
        out = os.path.join(self.d, "g.csv")
        data = run_json("dedupe.py", fx("google.csv"), "-o", out)
        self.assertEqual(data["format"], "google")


class Info(unittest.TestCase):
    def test_reports_problems(self):
        data = run_json("info.py", fx("android21.vcf"), fx("spanish-semicolon.csv"), fx("iphone.vcf"))
        issues = " ".join(data["issues"])
        self.assertIn("vCard 2.1", issues)
        self.assertIn("garbled accents", issues)
        self.assertIn("no name", issues)
        self.assertEqual(data["duplicate_groups"], 1)
        self.assertEqual(data["total_contacts"], 7)


class BigFile(unittest.TestCase):
    def test_5000_contacts(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "big.vcf")
            with open(p, "w", encoding="utf-8") as f:
                for i in range(5000):
                    f.write(f"BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Person {i}\r\nTEL:+1555{i % 4000:07d}\r\nEND:VCARD\r\n")
            data = run_json("dedupe.py", p, "--dry-run")
            self.assertEqual(data["duplicate_groups"], 1000)
            data = run_json("info.py", p)
            self.assertTrue(any("3,000" in i for i in data["issues"]))


if __name__ == "__main__":
    unittest.main()

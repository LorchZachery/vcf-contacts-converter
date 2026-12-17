import os
import tempfile
import unittest

from helpers import fx
import contactkit as ck


class VCardReading(unittest.TestCase):
    def test_iphone_vcard_30(self):
        cs, rep = ck.read_contacts(fx("iphone.vcf"))
        self.assertEqual(len(cs), 2)
        j = cs[0]
        self.assertEqual(j["fn"], "Johnny Appleseed")
        self.assertEqual(j["n"]["family"], "Appleseed")
        self.assertEqual(j["org"], "Orchard Co.")
        self.assertEqual(j["department"], "Sales")
        self.assertEqual(j["phones"][0]["value"], "+1 (555) 123-4567")
        self.assertIn("cell", j["phones"][0]["types"])  # from item1.X-ABLabel _$!<Mobile>!$_
        self.assertIn("pref", j["phones"][0]["types"])
        self.assertEqual(j["addresses"][0]["street"], "12 Main St\nApt 4")
        self.assertEqual(j["addresses"][0]["postal"], "62701")
        self.assertEqual(j["note"], "Met at the market, likes apples.")
        self.assertTrue(j["photo"]["value"].endswith("/2Q=="))  # folded base64 joined
        self.assertTrue(any(x.startswith("X-SOCIALPROFILE") for x in j["extra"]))
        z = cs[1]
        self.assertEqual(z["n"]["given"], "Zoë")
        self.assertIn("folded onto a second line", z["note"])
        self.assertEqual(rep["versions"], {"3.0": 2})

    def test_vcard_21_quoted_printable(self):
        cs, rep = ck.read_contacts(fx("android21.vcf"))
        self.assertEqual(cs[0]["fn"], "José Ñúñez")
        self.assertEqual(cs[0]["n"]["family"], "Ñúñez")
        self.assertEqual(cs[0]["note"], "Línea uno\r\nLínea dos con más texto para que la línea sea larga y tenga salto suave")
        self.assertEqual(cs[0]["phones"][0]["types"], ["cell", "pref"])
        self.assertEqual(rep["quoted_printable"], 3)
        self.assertEqual(cs[2]["fn"], "")
        self.assertEqual(ck.display_name(cs[2]), "0800 555 0199")

    def test_cut_off_file_is_read_and_reported(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "cut.vcf")
            with open(fx("iphone.vcf"), encoding="utf-8") as f:
                text = f.read()
            with open(p, "w", encoding="utf-8") as f:
                f.write(text[: text.rindex("END:VCARD")])
            cs, rep = ck.read_contacts(p)
            self.assertEqual(len(cs), 2)
            self.assertTrue(any("END:VCARD" in w for w in rep["warnings"]))

    def test_utf16_vcard(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "u16.vcf")
            with open(p, "w", encoding="utf-16") as f:
                f.write("BEGIN:VCARD\r\nVERSION:3.0\r\nFN:Åsa Öberg\r\nTEL:+46 70 123 45 67\r\nEND:VCARD\r\n")
            cs, _ = ck.read_contacts(p)
            self.assertEqual(cs[0]["fn"], "Åsa Öberg")

    def test_vcard_40_and_tel_uri(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "v4.vcf")
            with open(p, "w", encoding="utf-8") as f:
                f.write('BEGIN:VCARD\nVERSION:4.0\nFN:Ada\nTEL;VALUE=uri;TYPE="voice,cell";PREF=1:tel:+1-555-555-0100\n'
                        'EMAIL;TYPE=work:mailto:ada@example.com\nEND:VCARD\n')
            cs, _ = ck.read_contacts(p)
            self.assertEqual(cs[0]["phones"][0]["value"], "+1-555-555-0100")
            self.assertEqual(cs[0]["phones"][0]["types"], ["voice", "cell", "pref"])
            self.assertEqual(cs[0]["emails"][0]["value"], "ada@example.com")

    def test_not_a_contact_file(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "x.vcf")
            with open(p, "w") as f:
                f.write("hello\n")
            cs, rep = ck.read_contacts(p)
            self.assertEqual(cs, [])
            self.assertTrue(any("not a contact file" in w for w in rep["warnings"]))


class TableReading(unittest.TestCase):
    def test_google_csv(self):
        cs, rep = ck.read_contacts(fx("google.csv"))
        self.assertEqual(rep["table_kind"], "google")
        j = cs[0]
        self.assertEqual([p["value"] for p in j["phones"]], ["555.123.4567", "+1 555 222 3333", "+1 555 222 4444"])
        self.assertEqual(j["phones"][0]["types"], ["cell"])
        self.assertEqual(j["emails"][0]["types"], ["home"])
        self.assertEqual(j["categories"], ["Family"])
        self.assertEqual(j["addresses"][0]["city"], "Springfield")
        self.assertEqual(cs[1]["bday"], "--11-02")
        self.assertEqual(cs[1]["urls"][0]["value"], "https://ann.example.org")
        self.assertNotIn("Photo", rep["columns_unmapped"])

    def test_outlook_csv(self):
        cs, rep = ck.read_contacts(fx("outlook.csv"))
        self.assertEqual(rep["table_kind"], "outlook")
        p = cs[0]
        self.assertEqual(p["org"], "Contoso")
        self.assertEqual(p["title"], "Engineer")
        self.assertEqual({x["value"]: x["types"] for x in p["phones"]},
                         {"(206) 555-0100": ["cell"], "(206) 555-0101": ["work"]})
        self.assertEqual(p["addresses"][0]["types"], ["work"])
        self.assertIn("Office Location: Bldg 9", p["note"])  # unrecognized column kept in notes

    def test_xlsx_numbers_and_dates(self):
        cs, rep = ck.read_contacts(fx("contacts.xlsx"))
        self.assertEqual(cs[0]["phones"][0]["value"], "15551230001")
        self.assertEqual(cs[1]["phones"][0]["value"], "15551230002")  # 1.5551230002E10
        self.assertEqual(cs[0]["bday"], "1990-01-01")  # Excel serial 32874
        self.assertIn("Shoe size: 10", cs[0]["note"])
        self.assertEqual(rep["sheet"], "People")

    def test_headerless_csv(self):
        cs, rep = ck.read_contacts(fx("headerless.csv"))
        self.assertTrue(rep["headerless"])
        self.assertEqual([c["fn"] for c in cs], ["Mom", "Dad", "Plumber"])
        self.assertEqual(cs[1]["emails"][0]["value"], "dad@example.com")

    def test_semicolon_cp1252_and_mojibake(self):
        cs, rep = ck.read_contacts(fx("spanish-semicolon.csv"))
        self.assertIn("semicolon", rep["format"])
        self.assertEqual(rep["mojibake"], 1)
        self.assertEqual(cs[1]["fn"], "Marta Gómez")
        self.assertEqual(cs[0]["org"], "ACME")
        self.assertEqual(ck.fix_text_encoding(cs), 1)
        self.assertEqual(cs[0]["fn"], "José Pérez")

    def test_map_override_and_unmapped_drop(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "x.csv")
            with open(p, "w", encoding="utf-8") as f:
                f.write("Who,Cell #,Firm,Junk\nAl,555 010 1234,Acme,zzz\n")
            cs, rep = ck.read_contacts(p, {"Who": "fn", "Cell #": "phone:cell", "Firm": "org"}, unmapped="drop")
            self.assertEqual(cs[0]["fn"], "Al")
            self.assertEqual(cs[0]["phones"][0], {"value": "555 010 1234", "types": ["cell"]})
            self.assertEqual(cs[0]["org"], "Acme")
            self.assertEqual(cs[0]["note"], "")

    def test_old_xls_refused(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "old.xls")
            with open(p, "wb") as f:
                f.write(b"\xd0\xcf\x11\xe0" + b"\x00" * 100)
            with self.assertRaises(ck.ContactError):
                ck.read_contacts(p)


class Names(unittest.TestCase):
    def split(self, full):
        n = {"family": "", "given": "", "additional": "", "prefix": "", "suffix": ""}
        ck.split_name(full, n)
        return n

    def test_name_forms(self):
        self.assertEqual(self.split("Garcia, Maria")["family"], "Garcia")
        self.assertEqual(self.split("Müller, Zoë")["given"], "Zoë")
        n = self.split("John Q. Smith Jr.")
        self.assertEqual((n["given"], n["additional"], n["family"], n["suffix"]), ("John", "Q.", "Smith", "Jr."))
        n = self.split("Dr. Ann Lee")
        self.assertEqual((n["prefix"], n["given"], n["family"]), ("Dr.", "Ann", "Lee"))
        self.assertEqual(self.split("Ludwig van Beethoven")["family"], "van Beethoven")
        self.assertEqual(self.split("John Smith, Jr.")["suffix"], "Jr.")
        self.assertEqual(self.split("Cher")["given"], "Cher")

    def test_comma_name_rewritten(self):
        c = ck.new_contact()
        c["fn"] = "Garcia, Maria"
        ck.fill_names(c)
        self.assertEqual(c["fn"], "Maria Garcia")

    def test_dates(self):
        self.assertEqual(ck.norm_date("5/17/1970"), "1970-05-17")
        self.assertEqual(ck.norm_date("17.05.1970"), "1970-05-17")
        self.assertIsNone(ck.norm_date("5/6/1970"))  # ambiguous
        self.assertIsNone(ck.norm_date("0/0/00"))
        self.assertEqual(ck.norm_date("--07-04"), "--07-04")
        self.assertFalse(ck.looks_phone("03/15/2019"))
        self.assertFalse(ck.looks_phone("12345"))


class Phones(unittest.TestCase):
    def test_keys_match_across_formats(self):
        self.assertEqual(ck.phone_key("+1 (555) 123-4567"), ck.phone_key("555.123.4567"))
        self.assertEqual(ck.phone_key("0044 20 7946 0958"), ck.phone_key("+44 20 7946 0958"))
        self.assertEqual(ck.phone_key("911"), "")

    def test_e164(self):
        self.assertEqual(ck.format_phone("(555) 234-4567", "e164", "1")[0], "+15552344567")
        self.assertEqual(ck.format_phone("1-555-234-4567", "e164", "1")[0], "+15552344567")
        self.assertIn("not a valid North American", ck.format_phone("(123) 555-0101", "e164", "1")[1])
        self.assertIn("not a valid North American", ck.format_phone("087 123 4567", "e164", "1")[1])
        self.assertEqual(ck.format_phone("+44 (0)20 7946 0958", "e164", None)[0], "+442079460958")
        self.assertEqual(ck.format_phone("020 7946 0958", "e164", "44")[0], "+442079460958")
        self.assertEqual(ck.format_phone("0044 20 7946 0958", "e164", None)[0], "+442079460958")
        self.assertEqual(ck.format_phone("555 234 4567 x12", "e164", "1")[0], "+15552344567 ext. 12")
        v, why = ck.format_phone("555 1234", "e164", None)
        self.assertEqual(v, "555 1234")
        self.assertIn("country code", why)
        self.assertIsNotNone(ck.format_phone("911", "e164", "1")[1])


if __name__ == "__main__":
    unittest.main()

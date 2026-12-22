import os
import sys
import tempfile
import unittest
import zipfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(HERE), "skills", "vcf-contacts-converter", "scripts"))
import contactkit as ck  # noqa: E402


def read(text, name="c.csv"):
    with tempfile.TemporaryDirectory() as d:
        p = os.path.join(d, name)
        with open(p, "w", encoding="utf-8") as f:
            f.write(text)
        return ck.read_contacts(p)


class DamagedNumbers(unittest.TestCase):
    def test_rounded_number_is_never_invented(self):
        cs, rep = read("Name,Phone\nAna Ruiz,5.55201E+09\nLeo Park,555-201-3344\n")
        self.assertEqual([], cs[0]["phones"])
        self.assertIn("5.55201E+09", cs[0]["note"])
        self.assertEqual("555-201-3344", cs[1]["phones"][0]["value"])
        self.assertTrue(any("shortened" in w for w in rep["warnings"]))

    def test_all_digits_present_still_expands(self):
        self.assertEqual("15552013344", ck._excel_number("1.5552013344E10"))
        self.assertEqual("5552010000", ck._excel_number("5.55201E9", exact=True))  # .xlsx cells keep every digit


class QualifiedHeaders(unittest.TestCase):
    def test_player_and_parent_columns(self):
        cs, _ = read("Player First Name,Player Last Name,Parent Email,Parent Phone,Team Name\n"
                     "Ana,Ruiz,a@example.com; b@example.com,555-201-3344,Hawks\n")
        c = cs[0]
        self.assertEqual(("Ana", "Ruiz"), (c["n"]["given"], c["n"]["family"]))
        self.assertEqual([("a@example.com", ["Parent"]), ("b@example.com", ["Parent"])],
                         [(e["value"], e["types"]) for e in c["emails"]])
        self.assertEqual(["Parent"], c["phones"][0]["types"])
        self.assertIn("Team Name: Hawks", c["note"])

    def test_second_person_goes_to_notes(self):
        cs, _ = read("Student Name,Guardian Name,Phone\nAna Ruiz,Rosa Ruiz,555-201-3344\n")
        self.assertEqual("Ana Ruiz", cs[0]["fn"])
        self.assertIn("Rosa Ruiz", cs[0]["note"])


class Names(unittest.TestCase):
    def test_extension_is_not_a_last_name(self):
        cs, _ = read("Phone,City\n555.201.3344 x12,Denver\n")
        self.assertFalse(any(ck.fill_names(cs[0])["n"].values()))

    def test_school_label_is_kept(self):
        cs, _ = read("BEGIN:VCARD\nVERSION:3.0\nFN:Ana\nitem1.TEL:5552013344\nitem1.X-ABLabel:School\nEND:VCARD\n", "a.vcf")
        self.assertIn("School", ck.write_vcard(cs[0]))


class Zips(unittest.TestCase):
    def test_zip_that_is_not_a_workbook(self):
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "contacts.zip")
            with zipfile.ZipFile(p, "w") as z:
                z.writestr("Contacts/All.vcf", "x")
            with self.assertRaisesRegex(ck.ContactError, "All.vcf"):
                ck.read_contacts(p)


if __name__ == "__main__":
    unittest.main()

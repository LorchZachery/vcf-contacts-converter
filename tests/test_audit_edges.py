"""Edges from the audit: runnable suggested commands, bad --split, and 2.1 lines kept as-is."""
import tempfile
import os
import unittest

from helpers import fx, run, run_json


class CliEdges(unittest.TestCase):
    def test_combine_command_has_real_path(self):
        fixes = run_json("info.py", fx("iphone.vcf"), fx("android21.vcf"))["suggested_fixes"]
        combine = next(f for f in fixes if "combines the files" in f)
        self.assertNotIn("{", combine)
        self.assertIn("all-contacts.vcf", combine)

    def test_split_below_one_is_refused(self):
        out = os.path.join(tempfile.mkdtemp(), "out.vcf")
        for n in ("0", "-1"):
            p = run("convert.py", fx("iphone.vcf"), "--split", n, "-o", out, check=False)
            self.assertNotEqual(p.returncode, 0, n)
            self.assertIn("--split", p.stderr)

    def test_kept_21_lines_are_decoded_for_30(self):
        d = tempfile.mkdtemp()
        src, out = os.path.join(d, "old.vcf"), os.path.join(d, "new.vcf")
        with open(src, "w", encoding="utf-8", newline="") as f:
            f.write("BEGIN:VCARD\r\nVERSION:2.1\r\nN:Doe;Jane\r\nFN:Jane Doe\r\n"
                    "X-ANDROID-CUSTOM;CHARSET=UTF-8;ENCODING=QUOTED-PRINTABLE:vnd.android.cursor.item/nickname;Caf=C3=A9;1\r\n"
                    "END:VCARD\r\n")
        run("convert.py", src, "-o", out)
        with open(out, encoding="utf-8") as f:
            text = f.read()
        self.assertIn("X-ANDROID-CUSTOM:vnd.android.cursor.item/nickname;Café;1", text)
        self.assertNotIn("QUOTED-PRINTABLE", text)


if __name__ == "__main__":
    unittest.main()

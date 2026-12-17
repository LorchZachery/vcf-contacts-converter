"""iPhone custom labels (itemN.X-ABLabel) stay with the line they label, through convert and dedupe."""
import os
import re
import tempfile
import unittest

from helpers import run

# The relation comes first, so a rewritten custom phone label would also be item1.
CARD = ("BEGIN:VCARD\r\nVERSION:3.0\r\nN:Lee;Ann;;;\r\nFN:Ann Lee\r\n"
        "item1.X-ABRELATEDNAMES;type=pref:{rel}\r\nitem1.X-ABLabel:_$!<Spouse>!$_\r\n"
        "item2.TEL;type=pref:+1 555 201 3344\r\nitem2.X-ABLabel:Boat\r\n"
        "item3.X-ABDATE;type=pref:2010-06-01\r\nitem3.X-ABLabel:_$!<Anniversary>!$_\r\nEND:VCARD\r\n")


def labels(path):
    """{value line without group: its label} for every grouped line in the file."""
    with open(path, encoding="utf-8") as f:
        text = f.read()
    groups = {}
    for x in text.splitlines():
        m = re.match(r"^([A-Za-z0-9-]+)\.(.*)$", x)
        if m:
            groups.setdefault(m.group(1).lower(), []).append(m.group(2))
    out = {}
    for body in groups.values():
        label = next((b.split(":", 1)[1] for b in body if b.upper().startswith("X-ABLABEL")), None)
        for b in body:
            if not b.upper().startswith("X-ABLABEL"):
                out.setdefault(b, []).append(label)
    return out


class GroupedLabels(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.d = self.tmp.name

    def tearDown(self):
        self.tmp.cleanup()

    def write(self, name, text):
        p = os.path.join(self.d, name)
        with open(p, "w", encoding="utf-8", newline="") as f:
            f.write(text)
        return p

    def test_convert_keeps_each_label_on_its_line(self):
        out = os.path.join(self.d, "o.vcf")
        run("convert.py", self.write("a.vcf", CARD.format(rel="Sam Lee")), "-o", out)
        got = labels(out)
        self.assertEqual(got["X-ABRELATEDNAMES;type=pref:Sam Lee"], ["_$!<Spouse>!$_"])
        self.assertEqual(got["X-ABDATE;type=pref:2010-06-01"], ["_$!<Anniversary>!$_"])
        self.assertEqual(got["TEL;TYPE=PREF:+1 555 201 3344"], ["Boat"])

    def test_dedupe_merges_groups_without_mixing_or_doubling(self):
        a = self.write("a.vcf", CARD.format(rel="Sam Lee"))
        b = self.write("b.vcf", CARD.format(rel="Sam Lee") + CARD.format(rel="Jo Lee"))
        out = os.path.join(self.d, "m.vcf")
        run("dedupe.py", a, b, "-o", out)
        got = labels(out)
        self.assertEqual(got["X-ABRELATEDNAMES;type=pref:Sam Lee"], ["_$!<Spouse>!$_"])  # once, not three times
        self.assertEqual(got["X-ABRELATEDNAMES;type=pref:Jo Lee"], ["_$!<Spouse>!$_"])
        self.assertEqual(got["X-ABDATE;type=pref:2010-06-01"], ["_$!<Anniversary>!$_"])


if __name__ == "__main__":
    unittest.main()

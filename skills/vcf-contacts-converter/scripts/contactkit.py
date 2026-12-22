"""Shared reader/writer for contact files: vCard (.vcf 2.1, 3.0, 4.0), CSV (Google, Outlook,
any spreadsheet export) and Excel .xlsx. Python 3.9+ standard library only.

A contact is a plain dict (see new_contact). Everything a format can't hold is reported in
`warnings`, never dropped silently.
"""
import base64
import codecs
import csv
import io
import json
import os
import quopri
import re
import sys
import unicodedata
import zipfile
from xml.etree import ElementTree as ET

VERSION = "1.1.0"


class ContactError(Exception):
    """Bad input: the message is shown to the user and the script exits with code 1."""


# --------------------------------------------------------------------------- model

def new_contact():
    return {
        "fn": "",
        "n": {"family": "", "given": "", "additional": "", "prefix": "", "suffix": ""},
        "nickname": "",
        "org": "",
        "department": "",
        "title": "",
        "phones": [],      # {"value": str, "types": [str]}
        "emails": [],      # {"value": str, "types": [str]}
        "addresses": [],   # {"po","ext","street","city","region","postal","country","types"}
        "urls": [],        # {"value": str, "types": [str]}
        "bday": "",
        "note": "",
        "categories": [],
        "photo": None,     # {"params": str, "value": str} raw vCard property, kept as-is
        "extra": [],       # raw vCard lines we don't model (IMPP, X-SOCIALPROFILE...), kept for vCard output
        "source": "",
    }


ADDR_KEYS = ("po", "ext", "street", "city", "region", "postal", "country")


def display_name(c):
    if c["fn"].strip():
        return c["fn"].strip()
    n = c["n"]
    parts = [n["prefix"], n["given"], n["additional"], n["family"], n["suffix"]]
    name = " ".join(p for p in parts if p).strip()
    if name:
        return name
    if c["org"]:
        return c["org"]
    if c["emails"]:
        return c["emails"][0]["value"]
    if c["phones"]:
        return c["phones"][0]["value"]
    return ""


def is_empty(c):
    return not (display_name(c) or c["note"] or c["addresses"] or c["urls"])


def fill_names(c):
    """Make fn and n consistent: vCard 3.0 needs both."""
    n = c["n"]
    if not c["fn"].strip():
        c["fn"] = display_name(c)
    if not any(n.values()) and c["fn"] and c["fn"] not in (c["org"],) and "@" not in c["fn"] \
            and not re.fullmatch(r"[\d\s+().-]+", c["fn"]) and not looks_phone(c["fn"]):
        split_name(c["fn"], n)
        if "," in c["fn"]:
            c["fn"] = " ".join(x for x in (n["prefix"], n["given"], n["additional"], n["family"], n["suffix"]) if x)
    return c


PREFIXES = {"mr", "mrs", "ms", "miss", "mx", "dr", "prof", "rev", "sir", "dame", "fr", "hon", "sr", "sra", "srta"}
SUFFIXES = {"jr", "sr", "ii", "iii", "iv", "v", "phd", "md", "dds", "esq", "cpa", "rn", "dvm", "mba"}
PARTICLES = {"van", "von", "de", "del", "della", "da", "di", "du", "la", "le", "bin", "ibn", "al", "st", "ten", "ter", "dos", "das"}


def split_name(full, n):
    """'Dr. Ann Lee' / 'Garcia, Maria' / 'John Q. Smith Jr.' / 'Ludwig van Beethoven' -> n parts."""
    full = full.strip()
    m = re.fullmatch(r"([^,]+),\s*([^,]+?)(?:,\s*([^,]+))?", full)
    if m and len(m.group(1).split()) <= 3 and _norm_header(m.group(2).split()[0]) not in SUFFIXES:
        family, rest, suffix = m.group(1).strip(), m.group(2).strip(), (m.group(3) or "").strip()
        words = rest.split()
    else:
        words, family, suffix = full.split(), "", ""
        if "," in full:  # 'John Smith, Jr.'
            main, _, suf = full.partition(",")
            words, suffix = main.split(), suf.strip()
    prefix = []
    while len(words) > 1 and _norm_header(words[0]) in PREFIXES:
        prefix.append(words.pop(0))
    if not family:
        while len(words) > 1 and _norm_header(words[-1]) in SUFFIXES:
            suffix = (words.pop() + (" " + suffix if suffix else "")).strip()
        if len(words) == 1:
            n["given"] = words[0]
        else:
            i = len(words) - 1
            while i > 1 and words[i - 1].lower() in PARTICLES:
                i -= 1
            family = " ".join(words[i:])
            words = words[:i]
    if words:
        n["given"] = words[0]
        n["additional"] = " ".join(words[1:])
    n["family"] = family or n.get("family", "")
    n["prefix"] = " ".join(prefix)
    n["suffix"] = suffix


# --------------------------------------------------------------------------- decoding

def decode_bytes(data, warnings, label="file"):
    """Decode a text file. Returns str. Tries BOMs, UTF-8, then Windows-1252."""
    if data.startswith(codecs.BOM_UTF8):
        return data[3:].decode("utf-8", "replace")
    if data.startswith(codecs.BOM_UTF16_LE) or data.startswith(codecs.BOM_UTF16_BE):
        return data.decode("utf-16", "replace")
    # UTF-16 without BOM: lots of NUL bytes
    if data[:200].count(b"\x00") > 20:
        enc = "utf-16-le" if data[1:2] == b"\x00" else "utf-16-be"
        return data.decode(enc, "replace")
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        warnings.append(f"{label} is not UTF-8; read it as Windows-1252 (Western European). "
                        "Check that accented letters look right in the output.")
        return data.decode("cp1252", "replace")


MOJIBAKE = re.compile(r"Ã[\x80-\xbf¡-ÿ]|Â[\xa0-\xbf]|â€[\x80-\xbf™œ\"]|Ã©|Ã¨|Ã¶|Ã¼")


def fix_mojibake(s):
    """Undo UTF-8 text that was decoded as Windows-1252/Latin-1 ("JosÃ©" -> "José")."""
    if not s or not MOJIBAKE.search(s):
        return s
    for enc in ("cp1252", "latin-1"):
        try:
            fixed = s.encode(enc).decode("utf-8")
            return fixed
        except (UnicodeEncodeError, UnicodeDecodeError):
            continue
    return s


def has_mojibake(s):
    return bool(s and MOJIBAKE.search(s))


# --------------------------------------------------------------------------- vCard reading

PROP_RE = re.compile(r"^(?:(?P<group>[A-Za-z0-9-]+)\.)?(?P<name>[A-Za-z0-9-]+)(?P<params>(?:;[^:]*)?):(?P<value>.*)$", re.S)


def _split_params(s):
    """';TYPE=CELL;TYPE=pref;CHARSET=UTF-8' -> list of (key, value) with keys upper-cased."""
    out = []
    if not s:
        return out
    parts, cur, q = [], "", False
    for ch in s[1:]:
        if ch == '"':
            q = not q
            cur += ch
        elif ch == ";" and not q:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    for p in parts:
        if not p:
            continue
        if "=" in p:
            k, v = p.split("=", 1)
            out.append((k.strip().upper(), v.strip().strip('"')))
        else:  # vCard 2.1 bare type: TEL;CELL;VOICE
            out.append(("TYPE", p.strip()))
    return out


def _types(params):
    t = []
    for k, v in params:
        if k == "TYPE":
            for x in re.split(r",", v):
                x = x.strip().lower()
                if x and x not in t:
                    t.append(x)
        elif k == "PREF" and "pref" not in t:
            t.append("pref")
    return t


def _unescape(s):
    out, i = [], 0
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s):
            nx = s[i + 1]
            out.append("\n" if nx in "nN" else nx)
            i += 2
        else:
            out.append(ch)
            i += 1
    return "".join(out)


def _split_unescaped(s, sep):
    parts, cur, i = [], "", 0
    while i < len(s):
        ch = s[i]
        if ch == "\\" and i + 1 < len(s):
            cur += s[i:i + 2]
            i += 2
            continue
        if ch == sep:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
        i += 1
    parts.append(cur)
    return parts


def _logical_lines(text):
    """Unfold RFC 6350/2426 folded lines and vCard 2.1 quoted-printable soft breaks."""
    raw = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    lines = []
    qp_open = False
    for line in raw:
        if lines and line[:1] in (" ", "\t") and not qp_open:
            lines[-1] += line[1:]
            continue
        if qp_open:
            lines[-1] = lines[-1][:-1] + line
        else:
            lines.append(line)
        head = lines[-1].split(":", 1)[0].upper()
        qp_open = "QUOTED-PRINTABLE" in head and lines[-1].endswith("=")
    return lines


LABEL_MAP = {
    "mobile": "cell", "cell": "cell", "iphone": "cell", "main": "main", "home": "home", "work": "work",
    "other": "other", "home fax": "fax", "work fax": "fax", "fax": "fax", "pager": "pager",
    "homepage": "home", "personal": "home", "business": "work", "office": "work",
}


def _apple_label(v):
    m = re.match(r"_\$!<(.+?)>!\$_", v)
    return (m.group(1) if m else v).strip()


def parse_vcards(text, source="", warnings=None):
    """Parse every BEGIN:VCARD...END:VCARD block. Returns (contacts, stats)."""
    warnings = warnings if warnings is not None else []
    contacts, stats = [], {"versions": {}, "quoted_printable": 0, "photos": 0, "broken_cards": 0}
    cur, grouplabels, version = None, {}, ""
    pending_group = {}
    for ln, line in enumerate(_logical_lines(text), 1):
        if not line.strip():
            continue
        up = line.strip().upper()
        if up == "BEGIN:VCARD":
            if cur is not None:
                stats["broken_cards"] += 1
                _finish(cur, grouplabels, pending_group, contacts)
            cur, grouplabels, version, pending_group = new_contact(), {}, "", {}
            cur["source"] = f"{source}#{len(contacts) + 1}"
            continue
        if up == "END:VCARD":
            if cur is not None:
                stats["versions"][version or "unknown"] = stats["versions"].get(version or "unknown", 0) + 1
                _finish(cur, grouplabels, pending_group, contacts)
            cur = None
            continue
        if cur is None:
            continue
        m = PROP_RE.match(line)
        if not m:
            continue
        group, name, value = m.group("group"), m.group("name").upper(), m.group("value")
        params = _split_params(m.group("params"))
        pd = {k: v for k, v in params}
        enc = pd.get("ENCODING", "").upper()
        charset = pd.get("CHARSET", "utf-8")
        if enc in ("QUOTED-PRINTABLE", "QP"):
            stats["quoted_printable"] += 1
            try:
                value = quopri.decodestring(value.encode("latin-1", "replace")).decode(charset, "replace")
            except LookupError:
                value = quopri.decodestring(value.encode("latin-1", "replace")).decode("utf-8", "replace")
            # Lines kept as-is are written into vCard 3.0, which has no quoted-printable: store them decoded.
            kept = re.sub(r";(?:ENCODING=[^;]*|CHARSET=[^;]*|QUOTED-PRINTABLE)(?=;|$)", "", m.group("params"), flags=re.I)
            line = (f"{group}." if group else "") + m.group("name") + kept + ":" + re.sub(r"\r?\n", r"\\n", value)
        if name == "VERSION":
            version = value.strip()
            continue
        if name in ("PHOTO", "LOGO") :
            stats["photos"] += name == "PHOTO"
            if name == "PHOTO" and cur["photo"] is None:
                cur["photo"] = {"params": m.group("params"), "value": value.replace(" ", "")}
            else:
                cur["extra"].append(line)
            continue
        if name == "X-ABLABEL" and group:
            grouplabels[group.lower()] = (_apple_label(value), line)
            continue
        types = _types(params)
        if name == "FN":
            cur["fn"] = _unescape(value).strip()
        elif name == "N":
            parts = [_unescape(p).strip() for p in _split_unescaped(value, ";")] + [""] * 5
            cur["n"] = dict(zip(("family", "given", "additional", "prefix", "suffix"), parts[:5]))
        elif name == "NICKNAME":
            cur["nickname"] = _unescape(value).strip()
        elif name == "ORG":
            parts = [_unescape(p).strip() for p in _split_unescaped(value, ";")]
            cur["org"] = parts[0] if parts else ""
            cur["department"] = "; ".join(p for p in parts[1:] if p)
        elif name == "TITLE":
            cur["title"] = _unescape(value).strip()
        elif name == "TEL":
            v = _unescape(value).strip()
            if v.lower().startswith("tel:"):
                v = v[4:]
            if v:
                cur["phones"].append({"value": v, "types": types})
                if group:
                    pending_group.setdefault(group.lower(), []).append(cur["phones"][-1])
        elif name == "EMAIL":
            v = _unescape(value).strip()
            if v.lower().startswith("mailto:"):
                v = v[7:]
            if v:
                cur["emails"].append({"value": v, "types": [t for t in types if t != "internet"]})
                if group:
                    pending_group.setdefault(group.lower(), []).append(cur["emails"][-1])
        elif name == "ADR":
            parts = [_unescape(p).strip() for p in _split_unescaped(value, ";")] + [""] * 7
            a = dict(zip(ADDR_KEYS, parts[:7]))
            a["types"] = types
            if any(a[k] for k in ADDR_KEYS):
                cur["addresses"].append(a)
                if group:
                    pending_group.setdefault(group.lower(), []).append(a)
        elif name == "URL":
            v = _unescape(value).strip()
            if v:
                cur["urls"].append({"value": v, "types": types})
                if group:
                    pending_group.setdefault(group.lower(), []).append(cur["urls"][-1])
        elif name == "BDAY":
            v = value.strip()
            omit = pd.get("X-APPLE-OMIT-YEAR")
            if omit and v.startswith(omit):
                v = "--" + v[len(omit):].lstrip("-")
            cur["bday"] = norm_date(v) or v
        elif name == "NOTE":
            note = _unescape(value).strip()
            cur["note"] = (cur["note"] + "\n" + note).strip() if cur["note"] else note
        elif name == "CATEGORIES":
            cur["categories"] = [_unescape(p).strip() for p in _split_unescaped(value, ",") if p.strip()]
        elif name in ("PRODID", "REV", "UID", "X-ABUID", "LABEL", "SOURCE", "KIND", "X-ABADR"):
            if name in ("UID",):
                cur["extra"].append(line)
            continue
        else:
            cur["extra"].append(line)
    if cur is not None:
        stats["broken_cards"] += 1
        _finish(cur, grouplabels, pending_group, contacts)
    if stats["broken_cards"]:
        warnings.append(f"{source}: {stats['broken_cards']} contact(s) had no END:VCARD line (file cut off?). "
                        "They were read up to where they stop.")
    return contacts, stats


def _finish(c, grouplabels, pending_group, contacts):
    for g, (label, line) in grouplabels.items():
        if g not in pending_group:  # labels an unmodeled line (X-ABDATE, X-ABRELATEDNAMES...): keep it with it
            c["extra"].append(line)
    for g, items in pending_group.items():
        label = (grouplabels.get(g) or ("",))[0]
        if not label:
            continue
        t = LABEL_MAP.get(label.lower(), label)
        for it in items:
            if t not in it["types"]:
                it["types"].insert(0, t)
    contacts.append(c)


# --------------------------------------------------------------------------- vCard writing

def _escape(s):
    return (s or "").replace("\\", "\\\\").replace("\n", "\\n").replace(",", "\\,").replace(";", "\\;")


def _escape_comp(s):
    return (s or "").replace("\\", "\\\\").replace("\n", "\\n").replace(";", "\\;").replace(",", "\\,")


def _fold(line):
    """Fold at 75 octets without splitting a UTF-8 character."""
    b = line.encode("utf-8")
    if len(b) <= 75:
        return line + "\r\n"
    out, cur, limit = [], b"", 75
    for ch in line:
        e = ch.encode("utf-8")
        if len(cur) + len(e) > limit:
            out.append(cur.decode("utf-8"))
            cur, limit = b"", 74
        cur += e
    out.append(cur.decode("utf-8"))
    return "\r\n ".join(out) + "\r\n"


VCARD_TYPES = {"cell", "home", "work", "voice", "fax", "pager", "text", "video", "main", "other", "pref", "internet",
               "iphone"}


def _split_types(types):
    std = [t for t in types if t and t.lower() in VCARD_TYPES]
    custom = [t for t in types if t and t.lower() not in VCARD_TYPES and not t.lower().startswith("x-")]
    xs = [t for t in types if t and t.lower().startswith("x-")]
    for x in xs:  # labels that earlier tools wrote as X-NAME
        custom.append(re.sub(r"^(x-)+", "", x, flags=re.I).replace("-", " ").strip().title())
    return std, custom


def _type_param(types, version):
    ts = [t for t in types if t]
    if not ts:
        return ""
    clean = []
    for t in ts:
        t2 = t.lower()
        if t2 not in VCARD_TYPES:
            t2 = "x-" + re.sub(r"[^a-z0-9-]", "-", t2) if version == "3.0" else re.sub(r"[^a-z0-9-]", "-", t2)
        if t2 == "main":
            t2 = "work" if version == "4.0" else "main"
        if t2 not in clean:
            clean.append(t2)
    if version == "4.0":
        clean = [x for x in clean if x != "pref"]
        pref = ";PREF=1" if "pref" in [t.lower() for t in ts] else ""
        return (";TYPE=" + ",".join(clean) if clean else "") + pref
    return ";TYPE=" + ",".join(x.upper() for x in clean)


GROUP_RE = re.compile(r"^([A-Za-z0-9-]+)\.(.*)$", re.S)


def _by_group(lines):
    plain, groups = [], {}
    for x in lines:
        m = GROUP_RE.match(x)
        if m:
            groups.setdefault(m.group(1).lower(), []).append(m.group(2))
        else:
            plain.append(x)
    return plain, groups


def merge_extra(dst, src):
    """Add another contact's raw lines to dst, skipping copies. A grouped set (item2.X-ABDATE and its
    item2.X-ABLabel) moves as one under a group name dst doesn't use, so it keeps its own label."""
    _, groups = _by_group(dst)
    have = {tuple(sorted(v)) for v in groups.values()}
    plain, sgroups = _by_group(src)
    for x in plain:
        if x not in dst and not x.upper().startswith("UID"):
            dst.append(x)
    for body in sgroups.values():
        if tuple(sorted(body)) in have:
            continue
        have.add(tuple(sorted(body)))
        n = 1
        while f"merged{n}" in groups:
            n += 1
        groups[f"merged{n}"] = body
        dst += [f"merged{n}.{b}" for b in body]


def write_vcard(c, version="3.0", include_photo=True):
    c = fill_names(dict(c))
    lines = ["BEGIN:VCARD", f"VERSION:{version}"]
    n = c["n"]
    lines.append("N:" + ";".join(_escape_comp(n[k]) for k in ("family", "given", "additional", "prefix", "suffix")))
    lines.append("FN:" + _escape(c["fn"] or display_name(c)))
    if c["nickname"]:
        lines.append("NICKNAME:" + _escape(c["nickname"]))
    if c["org"] or c["department"]:
        lines.append("ORG:" + _escape_comp(c["org"]) + (";" + _escape_comp(c["department"]) if c["department"] else ""))
    if c["title"]:
        lines.append("TITLE:" + _escape(c["title"]))
    item = [0]

    def prop(name, types, value):
        std, custom = _split_types(types)
        if custom:
            item[0] += 1
            g = f"item{item[0]}."
            lines.append(g + name + _type_param(std, version) + ":" + value)
            lines.append(g + "X-ABLabel:" + _escape(custom[0]))
        else:
            lines.append(name + _type_param(std, version) + ":" + value)

    for p in c["phones"]:
        prop("TEL", p["types"], p["value"])
    for e in c["emails"]:
        ts = list(e["types"])
        if version == "3.0" and "internet" not in ts:
            ts = ["internet"] + ts
        prop("EMAIL", ts, e["value"])
    for a in c["addresses"]:
        prop("ADR", a.get("types", []), ";".join(_escape_comp(a.get(k, "")) for k in ADDR_KEYS))
    for u in c["urls"]:
        prop("URL", u["types"], u["value"])
    if c["bday"]:
        b = c["bday"]
        m = re.fullmatch(r"--(\d{2})-?(\d{2})", b)
        if m and version == "3.0":
            lines.append(f"BDAY;X-APPLE-OMIT-YEAR=1604:1604-{m.group(1)}-{m.group(2)}")
        elif m:
            lines.append(f"BDAY:--{m.group(1)}{m.group(2)}")
        else:
            lines.append("BDAY:" + b)
    if c["categories"]:
        lines.append("CATEGORIES:" + ",".join(_escape(x) for x in c["categories"]))
    if c["note"]:
        lines.append("NOTE:" + _escape(c["note"]))
    regroup = {}  # raw grouped lines get item numbers after the ones above, so labels never cross
    for x in c["extra"]:
        if re.match(r"(?i)^(?:[a-z0-9-]+\.)?(VERSION|BEGIN|END)[;:]", x):
            continue
        m = GROUP_RE.match(x)
        if m:
            if m.group(1).lower() not in regroup:
                item[0] += 1
                regroup[m.group(1).lower()] = f"item{item[0]}"
            x = regroup[m.group(1).lower()] + "." + m.group(2)
        lines.append(x)
    if include_photo and c["photo"]:
        val = c["photo"]["value"]
        pp = _split_params(c["photo"]["params"])
        enc = next((v for k, v in pp if k == "ENCODING"), "")
        vtype = next((v for k, v in pp if k == "TYPE" and v.upper() in ("JPEG", "JPG", "PNG", "GIF", "BMP", "HEIC")), "")
        if val.startswith("data:") or val.lower().startswith("http"):
            params = "" if version == "4.0" else ";VALUE=uri"
        else:
            params = ";ENCODING=b" + (f";TYPE={vtype.upper().replace('JPG', 'JPEG')}" if vtype else "")
            if not enc:
                params = ";ENCODING=b"
        if version == "4.0" and not val.startswith("data:") and re.search(r"(?i)ENCODING=B", params):
            mt = re.search(r"(?i)TYPE=([A-Za-z]+)", params)
            mime = "image/" + (mt.group(1).lower() if mt else "jpeg")
            params, val = "", f"data:{mime};base64,{val}"
        lines.append("PHOTO" + params + ":" + val)
    lines.append("END:VCARD")
    return "".join(_fold(x) for x in lines)


# --------------------------------------------------------------------------- tables (CSV / XLSX)

def _norm_header(h):
    h = unicodedata.normalize("NFKD", h or "")
    h = "".join(ch for ch in h if not unicodedata.combining(ch)).lower()
    return re.sub(r"[^a-z0-9]", "", h)


# Header synonyms for generic spreadsheets (after _norm_header). Value: (field, type)
GENERIC = {
    "name": ("fn", None), "fullname": ("fn", None), "contactname": ("fn", None), "displayname": ("fn", None),
    "contact": ("fn", None), "member": ("fn", None), "membername": ("fn", None), "customer": ("fn", None),
    "customername": ("fn", None), "client": ("fn", None), "clientname": ("fn", None), "person": ("fn", None),
    "student": ("fn", None), "studentname": ("fn", None), "employee": ("fn", None), "employeename": ("fn", None),
    "guest": ("fn", None), "guestname": ("fn", None), "nom": ("fn", None), "nombre": ("fn", None), "nome": ("fn", None),
    "firstname": ("given", None), "givenname": ("given", None), "first": ("given", None), "forename": ("given", None),
    "prenom": ("given", None), "vorname": ("given", None),
    "middlename": ("additional", None), "additionalname": ("additional", None), "middle": ("additional", None),
    "lastname": ("family", None), "surname": ("family", None), "familyname": ("family", None), "last": ("family", None),
    "apellido": ("family", None), "apellidos": ("family", None), "nachname": ("family", None),
    "prefix": ("prefix", None), "nameprefix": ("prefix", None), "suffix": ("suffix", None), "namesuffix": ("suffix", None),
    "nickname": ("nickname", None),
    "phone": ("phone", ""), "phonenumber": ("phone", ""), "telephone": ("phone", ""), "tel": ("phone", ""),
    "number": ("phone", ""), "contactnumber": ("phone", ""), "phoneno": ("phone", ""), "telefono": ("phone", ""),
    "telefon": ("phone", ""), "telephonenumber": ("phone", ""),
    "mobile": ("phone", "cell"), "mobilephone": ("phone", "cell"), "mobilenumber": ("phone", "cell"),
    "cell": ("phone", "cell"), "cellphone": ("phone", "cell"), "cellnumber": ("phone", "cell"),
    "whatsapp": ("phone", "cell"), "handy": ("phone", "cell"), "celular": ("phone", "cell"),
    "homephone": ("phone", "home"), "home": ("phone", "home"), "workphone": ("phone", "work"),
    "businessphone": ("phone", "work"), "officephone": ("phone", "work"), "work": ("phone", "work"),
    "fax": ("phone", "fax"), "otherphone": ("phone", "other"),
    "email": ("email", ""), "emailaddress": ("email", ""), "mail": ("email", ""), "workemail": ("email", "work"), "homeemail": ("email", "home"),
    "personalemail": ("email", "home"), "correo": ("email", ""),
    "company": ("org", None), "empresa": ("org", None), "compania": ("org", None), "firma": ("org", None),
    "entreprise": ("org", None), "societe": ("org", None), "organization": ("org", None), "organisation": ("org", None), "org": ("org", None),
    "business": ("org", None), "companyname": ("org", None), "employer": ("org", None),
    "department": ("department", None),
    "title": ("title", None), "jobtitle": ("title", None), "position": ("title", None), "role": ("title", None),
    "address": ("street", None), "street": ("street", None), "streetaddress": ("street", None),
    "homeaddress": ("street", None),
    "city": ("city", None), "town": ("city", None), "state": ("region", None), "province": ("region", None),
    "region": ("region", None), "county": ("region", None), "zip": ("postal", None), "zipcode": ("postal", None),
    "postalcode": ("postal", None), "postcode": ("postal", None), "country": ("country", None),
    "birthday": ("bday", None), "dob": ("bday", None), "dateofbirth": ("bday", None), "bday": ("bday", None),
    "birthdate": ("bday", None),
    "notes": ("note", None), "note": ("note", None), "comments": ("note", None), "comment": ("note", None),
    "website": ("url", ""), "url": ("url", ""), "web": ("url", ""), "webpage": ("url", ""), "homepage": ("url", ""),
    "group": ("categories", None), "groups": ("categories", None), "labels": ("categories", None),
    "tags": ("categories", None), "category": ("categories", None), "categories": ("categories", None),
}

OUTLOOK_PHONES = {"mobilephone": "cell", "homephone": "home", "home2phone": "home", "businessphone": "work",
                  "business2phone": "work", "otherphone": "other", "primaryphone": "pref", "companymainphone": "work",
                  "carphone": "other", "pager": "pager", "businessfax": "fax", "homefax": "fax", "otherfax": "fax",
                  "assistantsphone": "other", "callback": "other", "radiophone": "other", "isdn": "other",
                  "ttytddphone": "other", "telex": "other"}
OUTLOOK_ADDR = {"business": "work", "home": "home", "other": "other"}
ADDR_SUFFIX = {"street": "street", "street2": "street2", "street3": "street3", "city": "city", "state": "region",
               "postalcode": "postal", "countryregion": "country", "country": "country", "pobox": "po"}

PHONETIC = {"phoneticfirstname": "X-PHONETIC-FIRST-NAME", "phoneticmiddlename": "X-PHONETIC-MIDDLE-NAME",
            "phoneticlastname": "X-PHONETIC-LAST-NAME", "givenyomi": "X-PHONETIC-FIRST-NAME",
            "surnameyomi": "X-PHONETIC-LAST-NAME", "givennameyomi": "X-PHONETIC-FIRST-NAME",
            "familynameyomi": "X-PHONETIC-LAST-NAME"}

PHONE_CHARS = re.compile(r"^[\s\d+().\-/x#*ext.]+$", re.I)
DATE_RE = re.compile(r"\d{1,4}[/.-]\d{1,2}[/.-]\d{1,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?)?")
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")


def looks_phone(v):
    v = (v or "").strip()
    if not v or not PHONE_CHARS.match(v) or DATE_RE.fullmatch(v):
        return False
    return sum(ch.isdigit() for ch in v) >= 7


def looks_email(v):
    """One email address, or several split by commas, semicolons, spaces or slashes."""
    parts = [x for x in re.split(r"[;,|/\s]+", v or "") if x]
    return bool(parts) and all(EMAIL_RE.match(x) for x in parts)


def detect_table_kind(headers):
    hs = [_norm_header(h) for h in headers]
    s = set(hs)
    if any(re.fullmatch(r"(email|phone)1value", h) for h in hs):
        return "google"
    if {"firstname", "lastname"} <= s and ({"emailaddress", "mobilephone"} & s or "businessphone" in s):
        return "outlook"
    return "generic"


def lost_digits(v):
    """True for '5.55201E+09': Excel rounded the number when it saved the CSV, so the last digits are gone."""
    m = re.fullmatch(r"-?\d(?:[.,](\d+))?[eE]\+?(\d+)", (v or "").strip())
    return bool(m) and len((m.group(1) or "").rstrip("0")) < int(m.group(2)) and 6 <= int(m.group(2)) <= 15


def _excel_number(v, exact=False):
    """Excel stores phone numbers as numbers: '1.5551234567E10' -> '15551234567'. A CSV number that Excel already
    rounded is left as it is; exact=True (.xlsx cells, which keep every digit) expands it anyway."""
    if not exact and lost_digits(v):
        return v
    if re.fullmatch(r"-?\d+(\.\d+)?[eE][+-]?\d+", v) or re.fullmatch(r"\d+\.0+", v):
        try:
            f = float(v)
            if f.is_integer():
                return str(int(f))
        except ValueError:
            pass
    return v


def _excel_date(v):
    if re.fullmatch(r"\d{4,5}(\.0+)?", v):
        import datetime
        n = int(float(v))
        if 1 < n < 80000:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=n)).isoformat()
    return v


MONTHNAMES = {m: i for i, m in enumerate(["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], 1)}


def norm_date(v):
    """Return an ISO birthday ('1970-05-17' or '--05-17' with no year), or None if unclear.
    Slash dates are accepted only when the day can't be a month; otherwise None."""
    v = (v or "").strip()
    if not v or v in ("0/0/00", "00/00/0000", "0000-00-00"):
        return None
    m = re.fullmatch(r"(\d{4})-?(\d{2})-?(\d{2})(?:T.*)?", v)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m = re.fullmatch(r"--(\d{2})-?(\d{2})", v)
    if m:
        return f"--{m.group(1)}-{m.group(2)}"
    m = re.fullmatch(r"(\d{1,2})[/.-](\d{1,2})[/.-](\d{4})", v)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), m.group(3)
        if a > 12 and b <= 12:
            return f"{y}-{b:02d}-{a:02d}"
        if b > 12 and a <= 12:
            return f"{y}-{a:02d}-{b:02d}"
        return None
    m = re.fullmatch(r"(\d{4})[/.](\d{1,2})[/.](\d{1,2})", v)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}-{int(m.group(3)):02d}"
    m = re.fullmatch(r"([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2}),?\s+(\d{4})", v)
    if m and m.group(1).lower() in MONTHNAMES:
        return f"{m.group(3)}-{MONTHNAMES[m.group(1).lower()]:02d}-{int(m.group(2)):02d}"
    return None


OUTLOOK_DEFAULTS = {"0/0/00", "Unspecified", "Normal", "False"}


def table_to_contacts(headers, rows, source="", mapping=None, unmapped="note", warnings=None, info=None):
    """Turn spreadsheet rows into contacts. `mapping` = {header: field[:type]} overrides."""
    warnings = warnings if warnings is not None else []
    info = info if info is not None else {}
    mapping = {(_norm_header(k)): v for k, v in (mapping or {}).items()}
    kind = detect_table_kind(headers)
    info["kind"] = kind
    plan = []  # per column: (field, type, index_group) or None
    hs = [_norm_header(h) for h in headers]
    for i, h in enumerate(hs):
        orig = headers[i]
        if h in mapping:
            f, _, t = mapping[h].partition(":")
            plan.append(("map", f.strip().lower(), t.strip().lower() or None))
            continue
        plan.append(_plan_column(kind, h))
    if kind == "generic":
        _plan_qualified_names(headers, plan)
    # Content-based guess for columns we couldn't map by name
    for i, p in enumerate(plan):
        if p is not None or not hs[i] and not rows:
            continue
        vals = [r[i] for r in rows[:200] if i < len(r) and r[i].strip()]
        if not vals:
            continue
        if sum(looks_email(v) for v in vals) >= 0.8 * len(vals):
            plan[i] = ("map", "email", _whose(headers[i]))
        elif sum(looks_phone(_excel_number(v)) or lost_digits(v) for v in vals) >= 0.8 * len(vals) and \
                not hs[i].startswith(("zip", "postal", "id")) and hs[i] not in ("id", "no", "nr"):
            plan[i] = ("map", "phone", _whose(headers[i]))
    mapped = [(headers[i], p) for i, p in enumerate(plan) if p is not None]
    unm = [headers[i] for i, p in enumerate(plan) if p is None and headers[i].strip()]
    info["mapped"] = [f"{h} -> {_plan_label(p)}" for h, p in mapped]
    info["unmapped"] = unm
    contacts = []
    lost = 0
    for rn, row in enumerate(rows, 2 if headers else 1):
        if not any(c.strip() for c in row):
            continue
        c = new_contact()
        c["source"] = f"{source}:row {rn}"
        addrs = {}
        google = {}
        extras = []
        for i, val in enumerate(row):
            if i >= len(plan):
                if val.strip():
                    extras.append(("column " + str(i + 1), val.strip()))
                continue
            p = plan[i]
            val = (val or "").strip()
            if not val or (kind == "outlook" and val in OUTLOOK_DEFAULTS):
                continue
            if p is None:
                if headers and i < len(headers) and headers[i].strip():
                    extras.append((headers[i], val))
                elif not headers:
                    extras.append((f"column {i + 1}", val))
                continue
            _apply(c, p, val, addrs, google)
        for (kind_, idx), d in sorted(google.items(), key=lambda x: (x[0][0], x[0][1])):
            _apply_google(c, kind_, d)
        for key, a in addrs.items():
            street = "\n".join(x for x in (a.pop("street", ""), a.pop("street2", ""), a.pop("street3", "")) if x)
            a["street"] = street
            full = {k: a.get(k, "") for k in ADDR_KEYS}
            full["types"] = [key] if key not in ("", "generic") else []
            if any(full[k] for k in ADDR_KEYS):
                c["addresses"].append(full)
        if extras and unmapped == "note":
            add = "\n".join(f"{k}: {v}" for k, v in extras)
            c["note"] = (c["note"] + "\n" + add).strip() if c["note"] else add
        good = [p for p in c["phones"] if not lost_digits(p["value"])]
        if len(good) < len(c["phones"]):
            lost += 1
            bad = "\n".join("Phone damaged by Excel: " + p["value"] for p in c["phones"] if lost_digits(p["value"]))
            c["note"] = (c["note"] + "\n" + bad).strip()
            c["phones"] = good
        if is_empty(c) and not c["phones"] and not c["emails"]:
            continue
        contacts.append(c)
    if lost:
        warnings.append(f"{lost} contacts have a phone number that Excel shortened when it saved the CSV (like "
                        "5.55201E+09). The missing digits are not in this file, so the number was put in the contact's "
                        "note, not its phone field. Use the original .xlsx, or format the column as Text or Number "
                        "with no decimals and save the CSV again.")
    return contacts


PERSON_WORDS = {"player", "student", "child", "camper", "athlete", "participant", "attendee", "volunteer", "teacher",
                "staff", "coach", "patient", "tenant", "donor", "owner", "parent", "guardian", "primary", "contact",
                "customer", "client", "employee", "member", "guest", "user", "registrant", "applicant", "candidate"}
NAME_COLUMN = re.compile(r"(.+?)[\s_:-]+(first|given|last|middle|full|family)?[\s_-]*(name|surname)$", re.I)


HEADER_WORDS = re.compile(r"\b(name|surname|e-?mail|phone|cell|mobile|address|birthday|notes)\s*$", re.I)


def _whose(header):
    """The qualifier of a 'Parent Email' or 'Emergency Contact Phone' column, kept as the label. '' if there is none."""
    m = re.fullmatch(r"\s*([A-Za-z][A-Za-z' ]{2,30}?)['’]?s?[\s_-]+(?:e-?mail|phone|cell|mobile|telephone)"
                     r"(?:[\s_-]+(?:address|number|no\.?|#))?\s*", header or "", re.I)
    q = m.group(1).strip().title() if m else ""
    return "" if q.lower() in ("the", "your", "primary", "best", "preferred", "contact", "phone") else q


def _plan_qualified_names(headers, plan):
    """'Player First Name' / 'Player Last Name' columns, when the sheet has no plain name columns. If several people
    have columns (player, parent), the first one is the contact and the others stay unrecognized (kept in notes)."""
    if any(p and p[0] == "map" and p[1] in ("fn", "given", "family") for p in plan):
        return
    who = None
    for i, h in enumerate(headers):
        m = NAME_COLUMN.fullmatch((h or "").strip())
        if plan[i] is not None or not m:
            continue
        person, part = m.group(1).strip().lower(), (m.group(2) or "").lower()
        if not part and person.split()[-1].split("'")[0].rstrip("s") not in PERSON_WORDS and m.group(3).lower() == "name":
            continue  # "School Name", "Team name"
        if who is None:
            who = person
        if person == who:
            plan[i] = ("map", {"first": "given", "given": "given", "middle": "additional", "last": "family",
                               "family": "family"}.get(part, "family" if m.group(3).lower() == "surname" else "fn"), None)


def _plan_label(p):
    kind, f, t = p
    if kind == "skip":
        return "skipped"
    if kind == "google":
        return f"{f} {t[0]} {t[1] or 'value'}".strip()
    if kind == "addr":
        return f"address {t}" + (f" ({f})" if f else "")
    if f.startswith("extra:"):
        return f[6:]
    return f + (f" ({t})" if t else "")


def _plan_column(kind, h):
    if kind == "google":
        m = re.fullmatch(r"(email|phone|website|address|organization|relation|event|im|customfield)(\d+)(.*)", h)
        if m:
            what, idx, rest = m.group(1), int(m.group(2)), m.group(3)
            return ("google", what, (idx, rest))
        g = {"name": "fn", "givenname": "given", "firstname": "given", "additionalname": "additional",
             "middlename": "additional", "familyname": "family", "lastname": "family", "nameprefix": "prefix",
             "namesuffix": "suffix", "nickname": "nickname", "birthday": "bday", "notes": "note",
             "organizationname": "org", "organizationtitle": "title", "organizationdepartment": "department",
             "labels": "categories", "groupmembership": "categories"}
        if h in g:
            return ("map", g[h], None)
        if h in ("photo", "fileas"):
            return ("skip", "", None)
        if h in PHONETIC:
            return ("map", "extra:" + PHONETIC[h], None)
        if h in ("yominame", "shortname", "maidenname", "initials", "gender",
                                             "location", "billinginformation", "directoryserver", "mileage",
                                             "occupation", "hobby", "sensitivity", "priority", "subject",
                                             "language"):
            return None
    if kind == "outlook":
        if h in OUTLOOK_PHONES:
            return ("map", "phone", OUTLOOK_PHONES[h])
        m = re.fullmatch(r"(business|home|other)(street2|street3|street|city|state|postalcode|countryregion|pobox)", h)
        if m:
            return ("addr", OUTLOOK_ADDR[m.group(1)], ADDR_SUFFIX[m.group(2)])
        m = re.fullmatch(r"email(\d?)address", h)
        if m:
            return ("map", "email", "")
        if h in PHONETIC:
            return ("map", "extra:" + PHONETIC[h], None)
        if h == "personalwebpage":
            return ("map", "url", "home")
        o = {"firstname": "given", "middlename": "additional", "lastname": "family", "title": "prefix",
             "suffix": "suffix", "company": "org", "department": "department", "jobtitle": "title",
             "notes": "note", "webpage": "url", "birthday": "bday", "nickname": "nickname",
             "categories": "categories"}
        if h in o:
            return ("map", o[h], "" if o[h] == "url" else None)
        if h.startswith("email") and ("type" in h or "displayname" in h):
            return ("skip", "", None)
    if h in GENERIC:
        f, t = GENERIC[h]
        if f in ("street", "city", "region", "postal", "country"):
            return ("addr", "", f)
        return ("map", f, t)
    m = re.fullmatch(r"(phone|email|website)(\d+)(type|label)?", h)
    if m:
        return ("google", m.group(1), (int(m.group(2)), "label" if m.group(3) else "value"))
    m = re.fullmatch(r"address(\d+)(type|label)?", h)
    if m:
        return ("google", "address", (int(m.group(1)), "label" if m.group(2) else "formatted"))
    # "Phone 2", "Email (Work)", "Mobile Phone 2" ...
    m = re.fullmatch(r"(mobile|cell|home|work|business|other)?(phone|tel|telephone|email|mail)\d*(mobile|cell|home|work|business|other)?(\d*)", h)
    if m:
        t = m.group(1) or m.group(3) or ""
        t = {"mobile": "cell", "business": "work"}.get(t, t)
        return ("map", "email" if "mail" in m.group(2) else "phone", t)
    return None


def _apply(c, p, val, addrs, google):
    kind, f, t = p
    if kind == "skip" or f == "skip":
        return
    if kind == "google":
        idx, rest = t
        google.setdefault((f, idx), {})[rest] = val
        return
    if kind == "addr":
        a = addrs.setdefault(f, {})
        a[t] = (a.get(t, "") + " " + val).strip() if a.get(t) else val
        return
    if f.startswith("extra:"):
        c["extra"].append(f[6:].upper() + ":" + _escape(val))
        return
    if f == "phone":
        for v in re.split(r"\s*:::\s*|\s*[;|]\s*|\s*,\s+(?=[+\d(])|\s+/\s+|\n", _excel_number(val)):
            if v.strip():
                c["phones"].append({"value": v.strip(), "types": [t] if t else []})
    elif f == "email":
        for v in re.split(r"\s*:::\s*|\s*[;,|\s]\s*", val):
            if v.strip():
                c["emails"].append({"value": v.strip(), "types": [t] if t else []})
    elif f == "url":
        for v in re.split(r"\s*:::\s*", val):
            c["urls"].append({"value": v.strip(), "types": [t] if t else []})
    elif f in ("given", "family", "additional", "prefix", "suffix"):
        c["n"][f] = val
    elif f == "categories":
        for v in re.split(r"\s*:::\s*|\s*[;,]\s*", val):
            v = v.strip().lstrip("* ").strip()
            if v and v.lower() not in ("mycontacts", "my contacts", "starred") and v not in c["categories"]:
                c["categories"].append(v)
    elif f == "bday":
        v = _excel_date(val)
        iso = norm_date(v)
        if iso:
            c["bday"] = iso
        elif v not in ("0/0/00",):
            c["note"] = (c["note"] + "\n" if c["note"] else "") + f"Birthday: {v}"
    elif f == "note":
        c["note"] = (c["note"] + "\n" + val).strip() if c["note"] else val
    elif f in ("fn", "nickname", "org", "department", "title"):
        c[f] = val
    elif f in ADDR_KEYS or f == "street2":
        a = addrs.setdefault("", {})
        a[f] = val
    else:
        raise ContactError(f"Unknown field '{f}' in --map. Use one of: fn, given, family, additional, prefix, "
                           "suffix, nickname, org, department, title, phone[:type], email[:type], url, street, "
                           "city, region, postal, country, bday, note, categories.")


def _apply_google(c, what, d):
    label = d.get("label") or d.get("type") or ""
    label = label.strip().lstrip("* ").strip()
    types = []
    for lab in re.split(r"\s*:::\s*", label):
        if lab.lower() in ("work fax", "home fax"):
            types += [lab.lower().split()[0], "fax"]
        elif lab:
            types.append(LABEL_MAP.get(lab.lower(), lab))
    if what in ("phone", "email", "website"):
        val = d.get("value", "")
        for v in re.split(r"\s*:::\s*", val):
            if not v.strip():
                continue
            if what == "phone":
                c["phones"].append({"value": _excel_number(v.strip()), "types": list(types)})
            elif what == "email":
                c["emails"].append({"value": v.strip(), "types": list(types)})
            else:
                c["urls"].append({"value": v.strip(), "types": list(types)})
    elif what == "address":
        a = {"po": d.get("pobox", ""), "ext": d.get("extendedaddress", ""), "street": d.get("street", ""),
             "city": d.get("city", ""), "region": d.get("region", ""), "postal": d.get("postalcode", ""),
             "country": d.get("country", ""), "types": types}
        if not any(a[k] for k in ADDR_KEYS) and d.get("formatted"):
            a["street"] = d["formatted"]
        if any(a[k] for k in ADDR_KEYS):
            c["addresses"].append(a)
    elif what == "organization":
        if not c["org"]:
            c["org"] = d.get("name", "")
        if not c["title"]:
            c["title"] = d.get("title", "")
        if not c["department"]:
            c["department"] = d.get("department", "")
    elif what == "event" and "birthday" in label.lower() and not c["bday"]:
        c["bday"] = d.get("value", "")


def read_csv_rows(text):
    sample = text[:20000]
    delim = ","
    try:
        delim = csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        counts = {d: sample.split("\n", 1)[0].count(d) for d in ",;\t"}
        delim = max(counts, key=counts.get) if max(counts.values()) else ","
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    return [r for r in rows], delim


def has_header(rows):
    """A header row has no phone numbers or emails and at least one known column name."""
    if not rows:
        return False
    first = rows[0]
    if any(looks_email(v) or looks_phone(_excel_number(v)) for v in first):
        return False
    known = sum(1 for v in first if _norm_header(v) in GENERIC or _whose(v) or HEADER_WORDS.search(v) or
                _plan_column(detect_table_kind(first), _norm_header(v)))
    return known >= 1 or len(rows) == 1


def guess_headerless(rows):
    """No header row: guess each column from its content (name, phone, email)."""
    if not rows:
        return []
    ncol = max(len(r) for r in rows)
    heads = []
    used = set()
    for i in range(ncol):
        vals = [r[i] for r in rows[:200] if i < len(r) and r[i].strip()]
        if vals and sum(looks_email(v) for v in vals) >= 0.8 * len(vals):
            heads.append("Email")
        elif vals and sum(looks_phone(_excel_number(v)) for v in vals) >= 0.8 * len(vals):
            heads.append("Phone")
        elif "Name" not in used and vals:
            heads.append("Name")
            used.add("Name")
        else:
            heads.append(f"Column {i + 1}")
    return heads


# --- minimal .xlsx reader (first worksheet, or a named one)

NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
      "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}


def _col_index(ref):
    letters = re.match(r"[A-Z]+", ref).group(0)
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def read_xlsx_rows(path, sheet=None):
    try:
        z = zipfile.ZipFile(path)
    except zipfile.BadZipFile:
        raise ContactError(f"{path} is not a valid .xlsx file. Old .xls files aren't supported: "
                           "open it in Excel, Numbers or Google Sheets and save as .xlsx or .csv.")
    with z:
        names = set(z.namelist())
        if "xl/workbook.xml" not in names:
            inside = [n for n in names if n.lower().endswith((".vcf", ".csv", ".xlsx"))]
            raise ContactError(f"{path} is a zip but not an Excel workbook. " + (
                "Unzip it first; the contact files inside are: " + ", ".join(sorted(inside)[:5]) if inside else
                "Numbers and .ods files aren't supported: export the sheet as .xlsx or .csv."))
        shared = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter("{%s}t" % NS["m"])))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sheets = wb.findall("m:sheets/m:sheet", NS)
        if not sheets:
            raise ContactError(f"{path} has no worksheets.")
        pick = sheets[0]
        if sheet:
            for s in sheets:
                if s.get("name", "").lower() == sheet.lower():
                    pick = s
                    break
            else:
                raise ContactError(f"No sheet named '{sheet}'. Sheets: " + ", ".join(s.get("name") for s in sheets))
        rid = pick.get("{%s}id" % NS["r"])
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = None
        for r in rels.findall("pr:Relationship", NS):
            if r.get("Id") == rid:
                target = r.get("Target")
        target = target.lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        root = ET.fromstring(z.read(target))
        rows = []
        for row in root.iter("{%s}row" % NS["m"]):
            cur = {}
            for cell in row.findall("m:c", NS):
                ref = cell.get("r")
                idx = _col_index(ref) if ref else len(cur)
                t = cell.get("t")
                if t == "s":
                    v = cell.find("m:v", NS)
                    val = shared[int(v.text)] if v is not None and v.text else ""
                elif t == "inlineStr":
                    val = "".join(x.text or "" for x in cell.iter("{%s}t" % NS["m"]))
                else:
                    v = cell.find("m:v", NS)
                    val = v.text if v is not None and v.text else ""
                    val = _excel_number(val, exact=True)
                cur[idx] = val
            if cur:
                width = max(cur) + 1
                rows.append([cur.get(i, "") for i in range(width)])
            else:
                rows.append([])
        return rows, [s.get("name") for s in sheets], pick.get("name")


# --------------------------------------------------------------------------- top-level reading

def sniff_kind(path, data):
    ext = os.path.splitext(path)[1].lower()
    if data[:2] == b"PK":
        return "xlsx"
    head = data[:4096]
    for enc in ("utf-8", "utf-16", "latin-1"):
        try:
            t = head.decode(enc, "ignore").upper()
        except Exception:
            continue
        if "BEGIN:VCARD" in t.replace("\x00", ""):
            return "vcf"
    if ext in (".vcf", ".vcard"):
        return "vcf"
    if ext in (".xls",):
        raise ContactError(f"{path}: old .xls files aren't supported. Save it as .xlsx or .csv first.")
    if ext in (".numbers",):
        raise ContactError(f"{path}: Numbers files aren't supported. In Numbers, File > Export To > CSV.")
    return "csv"


def read_contacts(path, mapping=None, unmapped="note", sheet=None, header="auto"):
    """Read any supported contact file. Returns (contacts, report) where report holds format details."""
    if not os.path.exists(path):
        raise ContactError(f"File not found: {path}")
    if os.path.isdir(path):
        raise ContactError(f"{path} is a folder. Pass the .vcf, .csv or .xlsx files inside it.")
    with open(path, "rb") as f:
        data = f.read()
    warnings = []
    rep = {"file": path, "warnings": warnings}
    if not data.strip():
        rep["format"] = "empty"
        warnings.append(f"{os.path.basename(path)} is empty.")
        return [], rep
    kind = sniff_kind(path, data)
    name = os.path.basename(path)
    if kind == "vcf":
        text = decode_bytes(data, warnings, name)
        contacts, stats = parse_vcards(text, name, warnings)
        vs = stats["versions"]
        rep["format"] = "vCard " + ", ".join(f"{v} ({n})" for v, n in sorted(vs.items())) if vs else "vCard"
        rep.update(stats)
        if not contacts:
            warnings.append(f"{name} has no BEGIN:VCARD blocks: it is not a contact file.")
    else:
        if kind == "xlsx":
            rows, sheets, used = read_xlsx_rows(path, sheet)
            rep["sheets"] = sheets
            rep["sheet"] = used
            if len(sheets) > 1:
                warnings.append(f"{name} has {len(sheets)} sheets; read '{used}'. Use --sheet NAME for another.")
            fmt = "Excel .xlsx"
        else:
            text = decode_bytes(data, warnings, name)
            rows, delim = read_csv_rows(text)
            fmt = "CSV" + ({";": " (semicolon-separated)", "\t": " (tab-separated)", "|": " (pipe-separated)"}.get(delim, ""))
        while rows and not any(c.strip() for c in rows[0]):
            rows.pop(0)
        if header == "yes" or (header == "auto" and has_header(rows)):
            headers, body = rows[0] if rows else [], rows[1:]
        else:
            headers, body = guess_headerless(rows), rows
            rep["headerless"] = True
            warnings.append(f"{name} has no header row; guessed columns from their content: " + ", ".join(headers))
        info = {}
        contacts = table_to_contacts(headers, body, name, mapping, unmapped, warnings, info)
        kindname = {"google": "Google Contacts CSV", "outlook": "Outlook CSV", "generic": "spreadsheet"}[info["kind"]]
        rep["format"] = f"{fmt}, {kindname} columns"
        rep["table_kind"] = info["kind"]
        rep["columns_mapped"] = info["mapped"]
        rep["columns_unmapped"] = info["unmapped"]
        rep["rows"] = len([r for r in body if any(x.strip() for x in r)])
        if info["unmapped"]:
            where = "added to each contact's notes" if unmapped == "note" else "dropped (--unmapped drop)"
            warnings.append("Columns not recognized, " + where + ": " + ", ".join(info["unmapped"]) +
                            ". Map one with --map \"Column=field\".")
    mojibake = sum(1 for c in contacts if has_mojibake(display_name(c)) or has_mojibake(c["note"]))
    rep["mojibake"] = mojibake
    rep["contacts"] = len(contacts)
    return contacts, rep


def fix_text_encoding(contacts):
    """Repair mojibake in every text field. Returns the number of contacts changed."""
    changed = 0
    for c in contacts:
        before = json.dumps(c, ensure_ascii=False, sort_keys=True)
        for k in ("fn", "nickname", "org", "department", "title", "note"):
            c[k] = fix_mojibake(c[k])
        for k in c["n"]:
            c["n"][k] = fix_mojibake(c["n"][k])
        for a in c["addresses"]:
            for k in ADDR_KEYS:
                a[k] = fix_mojibake(a.get(k, ""))
        if json.dumps(c, ensure_ascii=False, sort_keys=True) != before:
            changed += 1
    return changed


# --------------------------------------------------------------------------- phones

def phone_digits(v):
    v = re.split(r"(?i)\s*(?:ext\.?|x|#|;ext=)\s*\d+\s*$", v.strip())[0]
    return re.sub(r"\D", "", v)


def phone_key(v):
    """Comparison key: last 10 digits when there are at least 10, else all digits (7+)."""
    v = v.strip()
    d = phone_digits(v)
    if v.startswith("00"):
        d = d[2:]
    if len(d) >= 10:
        return d[-10:]
    return d if len(d) >= 7 else ""


def format_phone(v, style="keep", country_code=None):
    """Return (new_value, note). style: keep | e164 | digits."""
    if style == "keep":
        return v, None
    raw = v.strip()
    ext = ""
    m = re.search(r"(?i)\s*(?:ext\.?|x|#|;ext=)\s*(\d+)\s*$", raw)
    if m:
        ext, raw = m.group(1), raw[:m.start()]
    raw = re.sub(r"\(0\)", "", raw)
    d = re.sub(r"\D", "", raw)
    if len(d) < 7:
        return v, "too short to format (short code?)"
    if raw.startswith("+"):
        e = "+" + d
    elif raw.startswith("00"):
        e = "+" + d[2:]
    elif country_code:
        cc = str(country_code).lstrip("+")
        if cc == "1":
            nat = d[1:] if len(d) == 11 and d.startswith("1") else d
            if len(nat) != 10:
                return v, "not a 10-digit North American number"
            if nat[0] in "01" or nat[3] in "01":
                return v, "not a valid North American number (area code or exchange starts with 0 or 1)"
            e = "+1" + nat
        else:
            if d.startswith(cc) and len(d) > 10:
                e = "+" + d
            else:
                e = "+" + cc + (d[1:] if d.startswith("0") else d)
    else:
        return v, "no country code (add --country-code)"
    if style == "digits":
        e = e[1:]
    if ext:
        e += f" ext. {ext}"
    if not (8 <= len(re.sub(r"\D", "", e.split(" ext")[0])) <= 15):
        return v, "wrong length for an international number"
    return e, None


# --------------------------------------------------------------------------- CSV writing

GOOGLE_HEAD = ["First Name", "Middle Name", "Last Name", "Name Prefix", "Name Suffix", "Nickname",
               "Organization Name", "Organization Title", "Organization Department", "Birthday", "Notes", "Labels"]


def _google_label(types):
    if "fax" in types:
        return "Home Fax" if "home" in types else "Work Fax"
    for t in types:
        if t in ("cell", "iphone"):
            return "Mobile"
        if t in ("home", "work", "other", "main", "pager"):
            return t.capitalize()
        if t == "fax":
            return "Home Fax" if "home" in types else "Work Fax"
    custom = [t for t in types if t not in ("pref", "voice", "internet", "fax")]
    if custom:
        return re.sub(r"^(x-)+", "", custom[0], flags=re.I) if custom[0].lower().startswith("x-") else custom[0]
    return "Work Fax" if "fax" in types else ""


def contacts_to_rows(contacts, flavor, warnings):
    if flavor == "google":
        return _google_rows(contacts)
    if flavor == "outlook":
        return _outlook_rows(contacts, warnings)
    return _generic_rows(contacts)


def _google_rows(contacts):
    np_ = max([len(c["phones"]) for c in contacts] + [1])
    ne = max([len(c["emails"]) for c in contacts] + [1])
    na = max([len(c["addresses"]) for c in contacts] + [0])
    nu = max([len(c["urls"]) for c in contacts] + [0])
    head = list(GOOGLE_HEAD)
    for i in range(1, ne + 1):
        head += [f"E-mail {i} - Label", f"E-mail {i} - Value"]
    for i in range(1, np_ + 1):
        head += [f"Phone {i} - Label", f"Phone {i} - Value"]
    for i in range(1, na + 1):
        head += [f"Address {i} - Label", f"Address {i} - Formatted", f"Address {i} - Street", f"Address {i} - City",
                 f"Address {i} - PO Box", f"Address {i} - Region", f"Address {i} - Postal Code",
                 f"Address {i} - Country", f"Address {i} - Extended Address"]
    for i in range(1, nu + 1):
        head += [f"Website {i} - Label", f"Website {i} - Value"]
    rows = [head]
    for c in contacts:
        c = fill_names(c)
        n = c["n"]
        given = n["given"] or ("" if n["family"] or c["fn"] == c["org"] else c["fn"])
        r = [given, n["additional"], n["family"], n["prefix"], n["suffix"], c["nickname"], c["org"], c["title"],
             c["department"], _bday_out(c["bday"]), c["note"], " ::: ".join(["* myContacts"] + c["categories"])]
        for i in range(ne):
            e = c["emails"][i] if i < len(c["emails"]) else None
            r += [_google_label(e["types"]) if e else "", e["value"] if e else ""]
        for i in range(np_):
            p = c["phones"][i] if i < len(c["phones"]) else None
            r += [_google_label(p["types"]) if p else "", p["value"] if p else ""]
        for i in range(na):
            a = c["addresses"][i] if i < len(c["addresses"]) else None
            if a:
                r += [_google_label(a.get("types", [])), format_address(a), a["street"], a["city"], a["po"],
                      a["region"], a["postal"], a["country"], a["ext"]]
            else:
                r += [""] * 9
        for i in range(nu):
            u = c["urls"][i] if i < len(c["urls"]) else None
            r += [_google_label(u["types"]) if u else "", u["value"] if u else ""]
        rows.append(r)
    return rows


def _bday_out(b):
    b = (b or "").strip()
    m = re.fullmatch(r"(\d{4})-?(\d{2})-?(\d{2})(?:T.*)?", b)
    if m:
        return f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
    m = re.fullmatch(r"--(\d{2})-?(\d{2})", b)
    if m:
        return f"--{m.group(1)}-{m.group(2)}"
    return b


def format_address(a):
    parts = [a.get("po", ""), a.get("ext", ""), a.get("street", "")]
    line2 = " ".join(x for x in (a.get("city", ""), a.get("region", ""), a.get("postal", "")) if x)
    return "\n".join(x for x in parts + [line2, a.get("country", "")] if x)


OUTLOOK_HEAD = ["First Name", "Middle Name", "Last Name", "Title", "Suffix", "Nickname", "Company", "Department",
                "Job Title", "Business Street", "Business City", "Business State", "Business Postal Code",
                "Business Country/Region", "Home Street", "Home City", "Home State", "Home Postal Code",
                "Home Country/Region", "Other Street", "Other City", "Other State", "Other Postal Code",
                "Other Country/Region", "Business Phone", "Business Phone 2", "Business Fax", "Home Phone",
                "Home Phone 2", "Mobile Phone", "Other Phone", "Pager", "E-mail Address", "E-mail 2 Address",
                "E-mail 3 Address", "Web Page", "Birthday", "Categories", "Notes"]


def _outlook_rows(contacts, warnings):
    rows = [OUTLOOK_HEAD]
    overflow = 0
    for c in contacts:
        c = fill_names(c)
        n = c["n"]
        d = {k: "" for k in OUTLOOK_HEAD}
        d.update({"First Name": n["given"] or ("" if n["family"] or c["fn"] == c["org"] else c["fn"]), "Middle Name": n["additional"],
                  "Last Name": n["family"], "Title": n["prefix"], "Suffix": n["suffix"], "Nickname": c["nickname"],
                  "Company": c["org"], "Department": c["department"], "Job Title": c["title"],
                  "Birthday": _bday_out(c["bday"]), "Categories": ";".join(c["categories"])})
        extra_notes = []
        if d["Birthday"].startswith("--"):
            extra_notes.append(f"Birthday (no year): {d['Birthday'][2:]}")
            d["Birthday"] = ""
        slots = {"cell": ["Mobile Phone"], "home": ["Home Phone", "Home Phone 2"],
                 "work": ["Business Phone", "Business Phone 2"], "fax": ["Business Fax"], "pager": ["Pager"],
                 "other": ["Other Phone"]}
        for p in c["phones"]:
            t = next((x for x in p["types"] if x in slots), None) or ("cell" if "iphone" in p["types"] else "other")
            for cand in slots[t] + ["Other Phone", "Mobile Phone", "Home Phone 2", "Business Phone 2"]:
                if not d[cand]:
                    d[cand] = p["value"]
                    break
            else:
                extra_notes.append(f"Phone: {p['value']}")
        for i, e in enumerate(c["emails"]):
            if i < 3:
                d[["E-mail Address", "E-mail 2 Address", "E-mail 3 Address"][i]] = e["value"]
            else:
                extra_notes.append(f"Email: {e['value']}")
        used = set()
        for a in c["addresses"]:
            t = next((x for x in a.get("types", []) if x in ("work", "home")), "other")
            key = {"work": "Business", "home": "Home", "other": "Other"}[t]
            if key in used:
                key = next((k for k in ("Other", "Home", "Business") if k not in used), None)
            if key is None:
                extra_notes.append("Address: " + format_address(a).replace("\n", ", "))
                continue
            used.add(key)
            d[f"{key} Street"] = "\n".join(x for x in (a["po"], a["ext"], a["street"]) if x)
            d[f"{key} City"], d[f"{key} State"] = a["city"], a["region"]
            d[f"{key} Postal Code"], d[f"{key} Country/Region"] = a["postal"], a["country"]
        if c["urls"]:
            d["Web Page"] = c["urls"][0]["value"]
            extra_notes += [f"Website: {u['value']}" for u in c["urls"][1:]]
        if extra_notes:
            overflow += 1
        d["Notes"] = "\n".join(x for x in [c["note"]] + extra_notes if x)
        rows.append([d[k] for k in OUTLOOK_HEAD])
    if overflow:
        warnings.append(f"{overflow} contact(s) had more phones, emails, addresses or websites than Outlook's "
                        "columns hold; the extras were put in Notes.")
    return rows


def _generic_rows(contacts):
    np_ = max([len(c["phones"]) for c in contacts] + [1])
    ne = max([len(c["emails"]) for c in contacts] + [1])
    na = max([len(c["addresses"]) for c in contacts] + [0])
    nu = max([len(c["urls"]) for c in contacts] + [0])
    head = ["Full Name", "Prefix", "First Name", "Middle Name", "Last Name", "Suffix", "Nickname",
            "Company", "Department", "Job Title"]
    for i in range(1, np_ + 1):
        head += [f"Phone {i}", f"Phone {i} Type"]
    for i in range(1, ne + 1):
        head += [f"Email {i}", f"Email {i} Type"]
    for i in range(1, na + 1):
        head += [f"Address {i}", f"Address {i} Type"]
    head += [f"Website {i}" for i in range(1, nu + 1)]
    head += ["Birthday", "Groups", "Notes"]
    rows = [head]
    for c in contacts:
        c = fill_names(c)
        n = c["n"]
        r = [c["fn"], n["prefix"], n["given"], n["additional"], n["family"], n["suffix"], c["nickname"],
             c["org"], c["department"], c["title"]]
        for i in range(np_):
            p = c["phones"][i] if i < len(c["phones"]) else None
            r += [p["value"], _google_label(p["types"])] if p else ["", ""]
        for i in range(ne):
            e = c["emails"][i] if i < len(c["emails"]) else None
            r += [e["value"], _google_label(e["types"])] if e else ["", ""]
        for i in range(na):
            a = c["addresses"][i] if i < len(c["addresses"]) else None
            r += [format_address(a).replace("\n", ", "), _google_label(a.get("types", []))] if a else ["", ""]
        r += [c["urls"][i]["value"] if i < len(c["urls"]) else "" for i in range(nu)]
        r += [_bday_out(c["bday"]), "; ".join(c["categories"]), c["note"]]
        rows.append(r)
    return rows


def write_table(rows, path, bom=True):
    with open(path, "w", encoding="utf-8-sig" if bom else "utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerows(rows)


# --------------------------------------------------------------------------- output helpers

def out_path(inp, suffix, ext, given=None):
    if given:
        return given
    base, _ = os.path.splitext(inp)
    return f"{base}-{suffix}{ext}"


def check_not_input(out, inputs, overwrite):
    for i in inputs:
        if os.path.abspath(out) == os.path.abspath(i) and not overwrite:
            raise ContactError(f"Refusing to overwrite the input file {out}. Pick another -o or pass --overwrite-input.")


def md_table(head, rows):
    def esc(x):
        return str(x).replace("|", "\\|").replace("\n", " ")
    out = ["| " + " | ".join(head) + " |", "|" + "|".join("---" for _ in head) + "|"]
    for r in rows:
        out.append("| " + " | ".join(esc(x) for x in r) + " |")
    return "\n".join(out)


def emit(report_md, data, as_json):
    if as_json:
        print(json.dumps(data, indent=2, ensure_ascii=False, default=str))
    else:
        print(report_md)


def run(main):
    try:
        sys.exit(main() or 0)
    except ContactError as e:
        print(f"Error: {e}", file=sys.stderr)
        sys.exit(1)


def parse_map(items):
    m = {}
    for it in items or []:
        if "=" not in it:
            raise ContactError(f"--map needs Column=field, got '{it}'")
        k, v = it.rsplit("=", 1)
        m[k.strip()] = v.strip()
    return m

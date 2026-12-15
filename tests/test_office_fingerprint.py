"""send.py sends a content fingerprint for Office files so the courier's upload robot can check them part by part
after SharePoint stamps its properties in (courier/verify.py, Nov 20 2026)."""
import io
import os
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "courier"))
import send  # noqa: E402

COURIER = Path(os.environ.get("TF_COURIER", "/home/claude/tf-courier"))


def docx_file() -> Path:
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", "<d/>")
    p = Path(tempfile.mkdtemp()) / "Form.docx"
    p.write_bytes(b.getvalue())
    return p


class Fingerprint(unittest.TestCase):
    def test_pdf_gets_none(self):
        p = Path(tempfile.mkdtemp()) / "Plan.pdf"
        p.write_bytes(b"%PDF-1")
        self.assertIsNone(send._office_fingerprint(COURIER, str(p), 6))

    def test_old_courier_clone_gets_none(self):
        p = docx_file()
        self.assertIsNone(send._office_fingerprint(Path(tempfile.mkdtemp()), str(p), p.stat().st_size))

    @unittest.skipUnless((COURIER / "courier" / "verify.py").exists(), "needs a courier clone with verify.py")
    def test_office_file_gets_its_parts(self):
        p = docx_file()
        fp = send._office_fingerprint(COURIER, str(p), p.stat().st_size)
        self.assertEqual(fp["kind"], "zip")
        self.assertIn("word/document.xml", fp["parts"])

    def test_too_big_gets_none(self):
        p = docx_file()
        self.assertIsNone(send._office_fingerprint(COURIER, str(p), 600 * 1024 * 1024))


def ole_file(body: bytes = b"email text " * 500, stamp: bytes = b"") -> bytes:
    """A small OLE2 file laid out like an Outlook .msg: a body stream and, when given, SharePoint's MsoDataStore."""
    import struct
    FREE, END, FATSECT = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD
    body = body.ljust(4096, b" ")
    stamp = stamp.ljust(4096, b" ") if stamp else b""
    pad = lambda b: b + bytes(-len(b) % 512)  # noqa: E731
    nb, ns = len(pad(body)) // 512, len(pad(stamp)) // 512
    chain = lambda first, n: [first + i + 1 for i in range(n - 1)] + ([END] if n else [])  # noqa: E731
    fat = [FATSECT, 2, END] + chain(3, nb) + chain(3 + nb, ns)
    fat += [FREE] * (128 - len(fat))

    def entry(name, kind, left=FREE, right=FREE, child=FREE, start=0, size=0):
        n = name.encode("utf-16-le") + b"\0\0"
        return (n.ljust(64, b"\0") + struct.pack("<HBB", len(n) if name else 0, kind, 1)
                + struct.pack("<III", left, right, child) + bytes(36) + struct.pack("<IQ", start, size))

    root = entry("Root Entry", 5, child=1, start=END)
    mail = entry("__substg1.0_1000001F", 2, left=2 if stamp else FREE, start=3, size=len(body))
    store = entry("MsoDataStore", 1, child=3) if stamp else entry("", 0)
    item = entry("Item", 2, start=3 + nb, size=len(stamp)) if stamp else entry("", 0)
    directory = (root + mail + store + item).ljust(1024, b"\0")
    head = (bytes.fromhex("d0cf11e0a1b11ae1") + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
            + struct.pack("<IIIIIIIII", 0, 1, 1, 0, 4096, END, 0, END, 0) + struct.pack("<I", 0)
            + struct.pack("<I", FREE) * 108)
    return head + struct.pack("<128I", *fat) + directory + pad(body) + pad(stamp)


@unittest.skipUnless((COURIER / "courier" / "verify.py").exists(), "needs a courier clone with verify.py")
class OutlookEmail(unittest.TestCase):
    """Dec 15 2026: SharePoint stamped an Outlook .msg and the courier failed a good file."""

    def fp(self, data: bytes, name: str = "RE_ Bid.msg"):
        p = Path(tempfile.mkdtemp()) / name
        p.write_bytes(data)
        return send._office_fingerprint(COURIER, str(p), len(data))

    def same(self, fp, back):
        sys.path.insert(0, str(COURIER / "courier"))
        import verify
        return verify.fingerprint_same(fp, back)

    def test_stamped_email_passes(self):
        fp = self.fp(ole_file())
        self.assertEqual(fp["kind"], "ole")
        self.assertEqual(self.same(fp, ole_file(stamp=b"SharePoint label")), "")

    def test_changed_email_still_fails(self):
        fp = self.fp(ole_file())
        bad = ole_file(body=b"email text " * 499 + b"email tex! ", stamp=b"SharePoint label")
        self.assertIn("content changed", self.same(fp, bad))

    def test_cut_short_email_still_fails(self):
        self.assertNotEqual(self.same(self.fp(ole_file()), ole_file(stamp=b"x")[:2000]), "")

    def test_name_does_not_matter(self):
        self.assertIsNotNone(self.fp(ole_file(), "no ending"))

    def test_missing_olefile_says_so(self):
        from contextlib import redirect_stderr
        from unittest import mock
        err = io.StringIO()
        with mock.patch.dict(sys.modules, {"olefile": None}), redirect_stderr(err):
            self.assertIsNone(self.fp(ole_file()))
        self.assertIn("olefile is not installed", err.getvalue())

    def test_plain_zip_and_misnamed_pdf_stay_byte_for_byte(self):
        b = io.BytesIO()
        with zipfile.ZipFile(b, "w") as z:
            z.writestr("plans/A1.pdf", "x")
        self.assertIsNone(self.fp(b.getvalue(), "Plans.zip"))
        self.assertIsNone(self.fp(b"%PDF-1.7 ...", "Really a PDF.msg"))


if __name__ == "__main__":
    unittest.main()

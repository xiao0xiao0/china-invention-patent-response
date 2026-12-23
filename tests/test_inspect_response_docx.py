"""Synthetic package fragments for the read-only inspector. No customer files."""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile

script = Path(__file__).resolve().parents[1] / "scripts" / "inspect_response_docx.py"
w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
o = "urn:schemas-microsoft-com:office:office"
props = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"

def inspect(body, *options):
    with tempfile.TemporaryDirectory() as tmp:
        f = Path(tmp) / "合成测试.docx"
        with ZipFile(f, "w") as z:
            if body is not None:
                z.writestr("word/document.xml", f'<w:document xmlns:w="{w}" xmlns:o="{o}"><w:body><w:p><w:r>{body}</w:r></w:p></w:body></w:document>')
            z.writestr("docProps/app.xml", f'<Properties xmlns="{props}"><Pages>3</Pages></Properties>')
        before = f.read_bytes()
        p = subprocess.run([sys.executable, "-B", "-X", "utf8", str(script),str(f),*options], text=True, encoding="utf-8",capture_output=True)
        if before != f.read_bytes():
            raise AssertionError("Inspector changed its input")
        return p.returncode, json.loads(p.stdout)

class Check(unittest.TestCase):
    def test_math(self):
        rc, data = inspect('<w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object><w:object><o:OLEObject ProgID="Excel.Sheet.12"/></w:object>')
        self.assertEqual((data["equation_dsmt4_markers"], data["ole_objects"]), (1,2))
    def test_plain_text(self):
        self.assertEqual(inspect('<w:t>Equation.DSMT4</w:t>')[1]["equation_dsmt4_markers"], 0)
    def test_cached_count(self):
        rc,data=inspect("<w:t>说明</w:t>", "--actual-pages", "13")
        self.assertEqual((data['paragraphs'],data['cached_pages_docprops'],data['actual_pages_supplied']), (1,3,13))
        self.assertTrue(any("differs" in x for x in data["warnings"]))
    def test_no_count(self):
        self.assertTrue(any("not authoritative" in x for x in inspect("<w:t>说明</w:t>")[1]["warnings"]))
    def test_placeholder(self):
        rc,data=inspect("<w:t>待核验</w:t>")
        self.assertEqual((rc,data["placeholders"]),(1,["待核验"]))
    def test_no_body_part(self):
        self.assertEqual(inspect(None)[0],2)
    def test_malformed_part(self):
        self.assertEqual(inspect("<w:t>")[0],2)

if __name__ == "__main__":
    unittest.main()

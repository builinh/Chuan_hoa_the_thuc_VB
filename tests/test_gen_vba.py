"""Kiểm thử bộ chuyển mã VBA UTF-8 -> ASCII (build/gen_vba.py)."""
import importlib.util
import os
import re
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
spec = importlib.util.spec_from_file_location("gen_vba", os.path.join(ROOT, "build", "gen_vba.py"))
gen = importlib.util.module_from_spec(spec)
spec.loader.exec_module(gen)


def decode_u(s: str) -> str:
    return re.sub(r"\\u([0-9A-Fa-f]{4})", lambda m: chr(int(m.group(1), 16)), s)


class TestConvert(unittest.TestCase):
    def test_chuoi_co_dau(self):
        out = gen.convert_line('    x = "Cục An toàn" & "abc"', "t")
        self.assertEqual(out, '    x = U("C\\u1EE5c An to\\u00E0n") & "abc"')
        self.assertEqual(decode_u("C\\u1EE5c An to\\u00E0n"), "Cục An toàn")

    def test_nhay_kep_trong_chuoi(self):
        out = gen.convert_line('s = "Nơi nhận ""x"""', "t")
        self.assertEqual(out, 's = U("N\\u01A1i nh\\u1EADn ""x""")')

    def test_chu_thich(self):
        out = gen.convert_line("x = 1 ' Cộng hòa \"Đ\"", "t")
        self.assertEqual(out, "x = 1 ' Cong hoa \"D\"")

    def test_const_co_dau_bi_tu_choi(self):
        with self.assertRaises(ValueError):
            gen.convert_line('Public Const A As String = "Hà Nội"', "t")

    def test_ascii_giu_nguyen(self):
        line = 'If c = "\'" Then x = "a"'
        self.assertEqual(gen.convert_line(line, "t"), line)

    def test_tat_ca_tep_nguon_chuyen_duoc_va_chi_ascii(self):
        src = os.path.join(ROOT, "src", "vba")
        for name in os.listdir(src):
            if not name.endswith((".bas", ".txt")):
                continue
            with open(os.path.join(src, name), encoding="utf-8") as f:
                for i, line in enumerate(f.read().splitlines()):
                    out = gen.convert_line(line, "%s:%d" % (name, i + 1))
                    out.encode("ascii")
                    self.assertLessEqual(len(out), 1000)


if __name__ == "__main__":
    unittest.main()

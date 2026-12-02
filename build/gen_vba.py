#!/usr/bin/env python3
"""
Chuyển mã nguồn VBA viết bằng UTF-8 (src/vba/*.bas, *.cls, *.frm.txt) sang dạng ASCII
để nhập vào trình soạn VBA:
  - Chuỗi "..." có ký tự ngoài ASCII  ->  U("...\\uXXXX...")
  - Chú thích có dấu                  ->  bỏ dấu tiếng Việt
Kiểm tra thêm: dòng không quá 1000 ký tự, không dùng chuỗi có dấu trong Const.

Dùng:  python3 build/gen_vba.py src/vba src/vba_ascii
"""
import os
import sys
import unicodedata


def fold(s: str) -> str:
    s = s.replace("đ", "d").replace("Đ", "D")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    return s.encode("ascii", "replace").decode("ascii")


def esc_literal(body: str) -> str:
    out = []
    for ch in body:
        if ord(ch) > 127:
            if ord(ch) > 0xFFFF:
                raise ValueError("Ký tự ngoài BMP: %r" % ch)
            out.append("\\u%04X" % ord(ch))
        else:
            out.append(ch)
    return "".join(out)


def convert_line(line: str, where: str) -> str:
    res = []
    i = 0
    n = len(line)
    while i < n:
        c = line[i]
        if c == '"':
            # đọc chuỗi, "" là dấu nháy kép bên trong
            j = i + 1
            body = []
            while j < n:
                if line[j] == '"':
                    if j + 1 < n and line[j + 1] == '"':
                        body.append('""')
                        j += 2
                        continue
                    break
                body.append(line[j])
                j += 1
            if j >= n:
                raise ValueError("%s: chuỗi chưa đóng: %s" % (where, line))
            text = "".join(body)
            if any(ord(ch) > 127 for ch in text):
                if line.lstrip().lower().startswith(("const ", "public const ", "private const ")):
                    raise ValueError("%s: Const không được chứa chuỗi có dấu: %s" % (where, line))
                if "\\u" in text:
                    raise ValueError("%s: chuỗi có dấu không được chứa \\u: %s" % (where, line))
                res.append('U("%s")' % esc_literal(text))
            else:
                res.append('"%s"' % text)
            i = j + 1
        elif c == "'":
            res.append(fold(line[i:]))
            break
        elif line[i:i + 4].lower() == "rem " and line[:i].strip() == "":
            res.append(fold(line[i:]))
            break
        else:
            if ord(c) > 127:
                raise ValueError("%s: ký tự có dấu ngoài chuỗi/chú thích: %s" % (where, line))
            res.append(c)
            i += 1
    out = "".join(res)
    if len(out) > 1000:
        raise ValueError("%s: dòng quá dài (%d ký tự)" % (where, len(out)))
    return out


def convert_file(src: str, dst: str) -> None:
    with open(src, encoding="utf-8-sig") as f:
        lines = f.read().splitlines()
    out = [convert_line(l, "%s:%d" % (os.path.basename(src), k + 1)) for k, l in enumerate(lines)]
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    # VBA cần CRLF
    with open(dst, "w", encoding="ascii", newline="\r\n") as f:
        f.write("\n".join(out) + "\n")


def main() -> int:
    src_dir = sys.argv[1] if len(sys.argv) > 1 else "src/vba"
    dst_dir = sys.argv[2] if len(sys.argv) > 2 else "src/vba_ascii"
    count = 0
    for name in sorted(os.listdir(src_dir)):
        if name.endswith((".bas", ".cls", ".txt")):
            convert_file(os.path.join(src_dir, name), os.path.join(dst_dir, name))
            count += 1
    print("Đã chuyển %d tệp vào %s" % (count, dst_dir))
    return 0


if __name__ == "__main__":
    sys.exit(main())

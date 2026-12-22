"""Extract text from a legacy OLE2 .doc file (Word 97-2003) without Word.

Usage: doc_ole_text.py <input.doc> <output.txt> [--tables]

Reads the WordDocument stream, resolves FIB fields, copies the main text
piece and, with --tables, the table cell texts, removing field codes.
"""
import struct
import sys

import olefile

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def read_fib(stream):
    data = stream
    wIdent, nFib = struct.unpack_from("<HH", data, 0)
    flags = struct.unpack_from("<H", data, 0x0A)[0]
    fWhichTblStm = (flags >> 9) & 1
    ccpText = struct.unpack_from("<i", data, 0x4C)[0]
    ccpFtn = struct.unpack_from("<i", data, 0x50)[0]
    ccpHdd = struct.unpack_from("<i", data, 0x54)[0]
    fcClx, lcbClx = struct.unpack_from("<ii", data, 0x01A2)
    return {
        "wIdent": wIdent,
        "nFib": nFib,
        "which": 1 if fWhichTblStm else 0,
        "ccpText": ccpText,
        "ccpFtn": ccpFtn,
        "ccpHdd": ccpHdd,
        "fcClx": fcClx,
        "lcbClx": lcbClx,
    }


def read_clx(table_stream, fc, lcb):
    clx = table_stream[fc:fc + lcb]
    i = 0
    piece_table = None
    while i < len(clx):
        kind = clx[i]
        if kind == 1:  # Prc
            cb = struct.unpack_from("<h", clx, i + 1)[0]
            i += 3 + cb
        elif kind == 2:  # Pcdt
            lcb_pt = struct.unpack_from("<I", clx, i + 1)[0]
            piece_table = clx[i + 5:i + 5 + lcb_pt]
            break
        else:
            raise ValueError(f"unexpected clx kind {kind}")
    return piece_table


def decode_pieces(word_stream, piece_table):
    """Return list of (cpStart, cpEnd, text)."""
    if piece_table is None:
        return []
    n = (len(piece_table) - 4) // 12
    cps = [struct.unpack_from("<I", piece_table, 4 * k)[0] for k in range(n + 1)]
    out = []
    for k in range(n):
        pcd = piece_table[4 * (n + 1) + 8 * k: 4 * (n + 1) + 8 * k + 8]
        fc_raw = struct.unpack_from("<I", pcd, 2)[0]
        compressed = (fc_raw & 0x40000000) != 0
        fc = fc_raw & 0x3FFFFFFF
        if compressed:
            fc = fc // 2
        ncp = cps[k + 1] - cps[k]
        if compressed:
            raw = word_stream[fc:fc + ncp]
            text = raw.decode("cp1251", errors="replace")
        else:
            raw = word_stream[fc:fc + 2 * ncp]
            text = raw.decode("utf-16-le", errors="replace")
        out.append((cps[k], cps[k + 1], text))
    return out


FIELD_BEGIN, FIELD_SEP, FIELD_END = "\x13", "\x14", "\x15"


def strip_fields(text):
    """Remove field instruction text (\x13 ... \x14) keeping the results."""
    result = []
    depth = []
    for ch in text:
        if ch == FIELD_BEGIN:
            depth.append("begin")
            continue
        if ch == FIELD_SEP:
            if depth:
                depth[-1] = "result"
            continue
        if ch == FIELD_END:
            if depth:
                depth.pop()
            continue
        if depth and depth[-1] == "begin":
            continue
        result.append(ch)
    return "".join(result)


def main():
    src, dst = sys.argv[1], sys.argv[2]
    with open(src, "rb") as f:
        if f.read(8) != OLE_MAGIC:
            raise SystemExit("not an OLE2 .doc file")
    ole = olefile.OleFileIO(src)
    word = ole.openstream("WordDocument").read()
    fib = read_fib(word)
    table_name = "1Table" if fib["which"] else "0Table"
    names = ["/".join(e) for e in ole.listdir()]
    table_stream = ole.openstream(table_name).read()
    pt = read_clx(table_stream, fib["fcClx"], fib["lcbClx"])
    pieces = decode_pieces(word, pt)
    full = "".join(t for _, _, t in pieces)
    full = strip_fields(full)
    full = full.replace("\r", "\n").replace("\x07", "\n").replace("\x0b", "\n")
    full = full.replace("\x0c", "\n").replace("\x01", "").replace("\x02", "")
    lines = [ln.rstrip() for ln in full.split("\n")]
    with open(dst, "w", encoding="utf-8") as f:
        for i, ln in enumerate(lines):
            if ln.strip():
                f.write(f"L{i:04d} {ln}\n")
    print("nFib:", fib["nFib"], "streams:", names)
    print("ccpText:", fib["ccpText"], "pieces:", len(pieces), "chars:", len(full))
    print("lines:", len([l for l in lines if l.strip()]))
    print("saved:", dst)


if __name__ == "__main__":
    main()

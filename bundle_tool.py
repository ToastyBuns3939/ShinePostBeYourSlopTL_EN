#!/usr/bin/env python3
"""
bundle_tool.py - take the game's TextAssets out of the Unity files and put patched ones back.

Needs Python 3.8+ and the `lz4` package (pip install lz4).  UnityPy is only used by the optional `verify --deep`.

With the mapping file (TextAssets.json: Name / PathID / Source for every TextAsset, Source relative to the game dump):

  unpack  <game_dir> <out_dir> --map TextAssets.json [--expect DIR]    -> one raw file per TextAsset + unpack_manifest.xlsx
  repack  <game_dir> <patched_dir> <out_dir> --map TextAssets.json     -> modified bundles/files in the original layout
  verify  <out_dir> <patched_dir> [--deep]                             re-read the written files, compare with yours

Mapping file: `unpack` saves bundle_mapping.json (same layout as TextAssets.json, plus the size of each game file) in its
output folder; `mesg_tool.py repack` copies it next to the patched files and `repack` here picks it up automatically,
so the slow scan only ever happens once. Use --rescan after a game update, --map to name a mapping explicitly.

Whenever the tool scans (no mapping file, or names missing from it) it prints one line per bundle it reads - path, size,
what is inside or why it failed - lists bundles skipped as too large, and writes scan_log.xlsx (one row per file looked at).
Without a mapping file the tool scans the folder itself:

  index   <bundle_dir> [-o index.xlsx]
  unpack  <bundle_dir> <out_dir>
  repack  <bundle_dir> <patched_dir> <out_dir> [--index index.xlsx]
  crc     <bundle> [<bundle> ...]

<game_dir> is the folder that contains `romfs` (or the romfs folder itself). Every command takes
--progress {auto,bar,lines,off}.

Files with the same TextAsset name in several places (UIRom_ja, UIStoryMenu_ja ...): the first one keeps the plain
name, copies with identical content are covered by it, copies with different content are unpacked as
`Name@<where>` (e.g. UIStoryMenu_ja@Content3). Repack applies a plain-name file to the first copy and to every copy
that has identical content, and a `Name@<where>` file only to that copy.

How repack works (UnityFS format 8 / serialized file format 22 = Unity 6000.0.x):
  * only the bytes of the TextAsset are replaced in the serialized file; object table entries, file-size fields,
    directory info, block info and bundle header are updated to match. Everything else is kept.
  * bundles (.bundle) and plain serialized files (globalgamemanagers, resources.assets ...) are both supported.
  * output goes to <out_dir>/<same relative path>, ready to copy into a LayeredFS romfs folder.

CRC (--match-crc, default both; bundles only): Addressables can store a CRC-32 per bundle and refuse a bundle that does
not match. Spare bytes are added (never referenced by the bundle's directory) and chosen so that the CRC-32 of the new
bundle equals the original's: 'data' = CRC of the decompressed data stream (4 bytes of padding inside the last block),
'file' = CRC of the whole file (4 bytes appended after the last block). Which definition the game uses is not known
from the bundle alone.
"""
import argparse, collections, hashlib, json, os, shutil, struct, sys, time, zlib

try:
    import lz4.block as _lz4
except ImportError:           # friendly message at first use
    _lz4 = None

SIG = b'UnityFS\0'
TEXTASSET = 49                # Unity class id
FORGE_LEN = 16


# ============================================================================ xlsx support (standard library only)
# One workbook = one sheet with a header row. Written/read without any third-party package.
import os, re, unicodedata, zipfile
import xml.etree.ElementTree as ET

_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
_RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
_XML_BAD = re.compile('[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]')
XLSX_STYLE = {'num': 2, 'text': 3, 'grey': 4, 'input': 5, 'wrap': 6}      # name -> cellXfs index

_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="%s">
<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>
<fills count="5"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFFFF2CC"/><bgColor indexed="64"/></patternFill></fill>
<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill></fills>
<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="7">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top"/></xf>
<xf numFmtId="49" fontId="0" fillId="4" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="49" fontId="0" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>
</cellXfs>
<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>""" % _NS


def _col(n):
    out = ''
    n += 1
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def _esc(s):
    return s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;').replace('"', '&quot;')


def _disp_width(s):
    return sum(2 if unicodedata.east_asian_width(ch) in 'WF' else 1 for ch in s)


def _row_lines(text, width):
    n = 0
    for part in text.split('\n'):
        n += max(1, -(-_disp_width(part) // max(1, width - 2)))
    return n


def xlsx_sheet_name(name):
    n = re.sub(r'[\[\]:*?/\\]', '_', name)
    return n[:31] or 'Sheet1'


def _cell(ref, v, style):
    if v is None or v == '':
        return '<c r="%s" s="%d"/>' % (ref, style) if style else ''             # keep style on empty cells
    if isinstance(v, bool):
        v = 'TRUE' if v else 'FALSE'
    if isinstance(v, int) and abs(v) < 10 ** 15:
        return '<c r="%s" s="%d"><v>%d</v></c>' % (ref, XLSX_STYLE['num'], v)
    if isinstance(v, float):
        return '<c r="%s" s="%d"><v>%r</v></c>' % (ref, XLSX_STYLE['num'], v)
    return '<c r="%s" s="%d" t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (
        ref, style, _esc(_XML_BAD.sub('\ufffd', str(v))))


def write_xlsx(path, columns, rows, sheet='Sheet1', widths=None, styles=None, auto_height=()):
    """Write one workbook with one sheet.
    columns: header names; rows: list of dicts (keyed by column) - values may be str / int / float / None.
    widths: {column: width in characters}; styles: {column: 'text'|'num'|'grey'|'input'|'wrap'} (default 'text').
    auto_height: columns whose wrapped text decides the row height."""
    widths, styles = dict(widths or {}), dict(styles or {})
    for c in columns:
        if c not in widths:
            sample = [_disp_width(str(r.get(c, ''))) for r in rows[:300] if r.get(c) is not None]
            widths[c] = max(8, min(60, max(sample + [len(c)]) + 2))
    sid = [XLSX_STYLE[styles.get(c, 'text')] for c in columns]
    x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="%s">' % _NS,
         '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
         '<selection pane="bottomLeft"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15"/><cols>']
    for i, c in enumerate(columns):
        x.append('<col min="%d" max="%d" width="%d" style="%d" customWidth="1"/>' % (i + 1, i + 1, widths[c], sid[i]))
    x.append('</cols><sheetData><row r="1">')
    x.append(''.join('<c r="%s1" s="1" t="inlineStr"><is><t>%s</t></is></c>' % (_col(i), _esc(c)) for i, c in enumerate(columns)))
    x.append('</row>')
    for n, r in enumerate(rows, start=2):
        cells = ''.join(_cell('%s%d' % (_col(i), n), r.get(c), sid[i]) for i, c in enumerate(columns))
        lines = max([_row_lines(str(r.get(c) or ''), widths[c]) for c in auto_height] or [1])
        ht = ' ht="%d" customHeight="1"' % min(409, 15 * lines) if lines > 1 else ''
        x.append('<row r="%d"%s>%s</row>' % (n, ht, cells))
    x.append('</sheetData><autoFilter ref="A1:%s%d"/></worksheet>' % (_col(len(columns) - 1), max(1, len(rows) + 1)))
    tmp = path + '.tmp'
    d = os.path.dirname(os.path.abspath(path))
    os.makedirs(d, exist_ok=True)
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>')
        z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        z.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<workbook xmlns="%s" xmlns:r="%s"><sheets><sheet name="%s" sheetId="1" r:id="rId1"/></sheets></workbook>'
                   % (_NS, _RNS, _esc(xlsx_sheet_name(sheet))))
        z.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
                   '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>')
        z.writestr('xl/styles.xml', _STYLES)
        z.writestr('xl/worksheets/sheet1.xml', ''.join(x))
    os.replace(tmp, path)


def _unesc(s):
    return re.sub(r'_x([0-9A-Fa-f]{4})_', lambda m: chr(int(m.group(1), 16)), s)


def _si_text(si):
    out = []
    for ch in si:
        tag = ch.tag.rsplit('}', 1)[-1]
        if tag == 't':
            out.append(ch.text or '')
        elif tag == 'r':
            out.extend((t.text or '') for t in ch if t.tag.rsplit('}', 1)[-1] == 't')
    return _unesc(''.join(out))


def _colnum(ref):
    n = 0
    for ch in re.match(r'[A-Z]+', ref).group():
        n = n * 26 + ord(ch) - 64
    return n - 1


def read_xlsx(path, required=()):
    """-> (columns, rows). Reads the first sheet whose header row contains all `required` column names
    (case-insensitive); keys are lower-cased header names, values are strings. Works with workbooks written by this
    tool, Excel, LibreOffice and Google Sheets."""
    z = zipfile.ZipFile(path)
    q = lambda t: '{%s}%s' % (_NS, t)
    shared = []
    if 'xl/sharedStrings.xml' in z.namelist():
        shared = [_si_text(si) for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(q('si'))]
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    sheets = []
    for sh in wb.iter(q('sheet')):
        tgt = rels[sh.get('{%s}id' % _RNS)].lstrip('/')
        sheets.append((sh.get('name'), tgt if tgt.startswith('xl/') else 'xl/' + tgt))
    need = [r.lower() for r in required]
    seen = []
    for name, part in sheets:
        grid = []
        for row in ET.fromstring(z.read(part)).iter(q('row')):
            cells = {}
            for c in row.iter(q('c')):
                t, v = c.get('t'), c.find(q('v'))
                if t == 'inlineStr':
                    is_ = c.find(q('is'))
                    val = _si_text(is_) if is_ is not None else ''
                elif v is None or v.text is None:
                    continue
                elif t == 's':
                    val = shared[int(v.text)]
                elif t in ('str', 'e'):
                    val = _unesc(v.text)
                elif t == 'b':
                    val = 'TRUE' if v.text == '1' else 'FALSE'
                else:
                    val = v.text
                    try:
                        f = float(val)
                        if f == int(f) and abs(f) < 1e15:
                            val = str(int(f))
                    except ValueError:
                        pass
                cells[_colnum(c.get('r'))] = val
            ri = int(row.get('r', len(grid) + 1))
            while len(grid) < ri - 1:
                grid.append({})
            grid.append(cells)
        if not grid:
            continue
        hdr = {v.strip().lower(): k for k, v in grid[0].items() if v.strip()}
        seen.append('%s: %s' % (name, ', '.join(hdr)))
        if all(n in hdr for n in need):
            cols = [h for h, _ in sorted(hdr.items(), key=lambda kv: kv[1])]
            rows = [{h: r.get(ci, '').replace('\r\n', '\n').replace('\r', '\n') for h, ci in hdr.items()}
                    for r in grid[1:] if r]
            return cols, rows
    raise ValueError('no sheet with the columns %s (found: %s)' % (', '.join(required), '; '.join(seen) or 'no data'))
# ============================================================================ end of xlsx support



class FormatError(Exception):
    pass


def need_lz4():
    if _lz4 is None:
        sys.exit('This tool needs the lz4 package:  pip install lz4')
    return _lz4


# ----------------------------------------------------------------------------- progress (same look as mesg_tool)
def _fmt_time(sec):
    sec = int(sec + 0.5)
    return '%d:%02d' % (sec // 60, sec % 60) if sec >= 60 else '%ds' % sec


class Progress:
    def __init__(self, title, total, mode='auto', width=24, name_width=24, persistent=False):
        """persistent=True: in auto mode keep one line per item even on a terminal (for logs you want to read back)."""
        self.title, self.total, self.n, self.width, self.name_width = title, total, 0, width, name_width
        self.t0 = time.time()
        self.tty = sys.stdout.isatty()
        self.mode = mode if mode != 'auto' else ('bar' if self.tty and not persistent else 'lines')
        self.prev = 0
        if self.mode != 'off':
            print('%s: %d item%s' % (title, total, '' if total == 1 else 's'))
            sys.stdout.flush()

    def _fmt(self, n, name, detail, eta):
        pct = n * 100 // max(1, self.total)
        fill = n * self.width // max(1, self.total)
        el = time.time() - self.t0
        tail = ''
        if eta and n < self.total and el > 1 and self.n:
            tail = '  ETA ' + _fmt_time(el / self.n * (self.total - self.n))
        return '[%*d/%d] %3d%% |%s%s| %-*s %s%s' % (
            len(str(self.total)), n, self.total, pct, '#' * fill, '-' * (self.width - fill),
            self.name_width, name[:self.name_width], detail, tail)

    def begin(self, name, detail='reading ...'):
        """Show the item that is being worked on right now (terminal only), so a slow item never looks like a freeze.
        The next step() replaces this line with the result."""
        if self.mode == 'off' or not self.tty:
            return
        line = self._fmt(self.n, name, detail, False) if self.mode == 'bar' else self._fmt(self.n + 1, name, detail, False)
        sys.stdout.write('\r' + line.ljust(self.prev))
        self.prev = len(line)
        sys.stdout.flush()

    def step(self, name, detail=''):
        self.n += 1
        if self.mode == 'off':
            return
        line = self._fmt(self.n, name, detail, True)
        if self.mode == 'bar':
            sys.stdout.write('\r' + line.ljust(self.prev))
            self.prev = len(line)
        else:
            sys.stdout.write(('\r' if self.prev else '') + line.ljust(self.prev) + '\n')
            self.prev = 0
        sys.stdout.flush()

    def finish(self, summary=''):
        if self.mode == 'bar':
            sys.stdout.write('\n')
        print('%s: done in %s%s' % (self.title, _fmt_time(time.time() - self.t0), (' - ' + summary) if summary else ''))
        sys.stdout.flush()


class Ticker:
    """One throttled status line for long phases that have no item count (rewritten on a terminal, a line every 5 s
    when output is redirected). Call it as often as you like."""

    def __init__(self, enabled=True):
        self.enabled, self.tty, self.last, self.prev = enabled, sys.stdout.isatty(), 0.0, 0

    def __call__(self, msg):
        if not self.enabled:
            return
        now = time.time()
        if now - self.last < (0.2 if self.tty else 5.0):
            return
        self.last = now
        if self.tty:
            cols = max(40, shutil.get_terminal_size((100, 20)).columns - 1)
            msg = msg[:cols]
            sys.stdout.write('\r' + msg.ljust(self.prev))
            self.prev = len(msg)
        else:
            print(msg)
        sys.stdout.flush()

    def done(self):
        if self.tty and self.prev:
            sys.stdout.write('\r' + ' ' * self.prev + '\r')
            sys.stdout.flush()
        self.prev = 0


# ----------------------------------------------------------------------------- UnityFS container
def _align(n, a):
    return (n + a - 1) // a * a


class Bundle:
    """Parsed UnityFS bundle (format 7/8). Decompressed node payloads are in .payloads."""

    def __init__(self, data):
        lz4 = need_lz4()
        if data[:8] != SIG:
            raise FormatError('not a UnityFS bundle')
        self.version = struct.unpack_from('>I', data, 8)[0]
        o = 12
        e = data.index(b'\0', o); self.player = data[o:e]; o = e + 1
        e = data.index(b'\0', o); self.engine = data[o:e]; o = e + 1
        self.total, csize, usize, self.flags = struct.unpack_from('>QIII', data, o); o += 20
        if self.total != len(data):
            raise FormatError('size field %d != file length %d' % (self.total, len(data)))
        if self.version >= 7:
            o = _align(o, 16)
        if self.flags & 0x80:
            raise FormatError('block info stored at the end of the file is not supported')
        info = data[o:o + csize]; o += csize
        c = self.flags & 0x3F
        if c in (2, 3):
            info = lz4.decompress(info, uncompressed_size=usize)
        elif c != 0:
            raise FormatError('block info compression %d (LZMA) is not supported' % c)
        self.info = info
        self.info_hash = info[:16]
        n = struct.unpack_from('>I', info, 16)[0]
        p = 20
        self.blocks = []
        for _ in range(n):
            self.blocks.append(list(struct.unpack_from('>IIH', info, p))); p += 10
        nn = struct.unpack_from('>I', info, p)[0]; p += 4
        self.nodes = []
        for _ in range(nn):
            off, size, fl = struct.unpack_from('>qqI', info, p); p += 20
            e = info.index(b'\0', p); self.nodes.append([off, size, fl, info[p:e]]); p = e + 1
        if self.flags & 0x200:
            o = _align(o, 16)
        stream = bytearray()
        for u, cs, bf in self.blocks:
            raw = data[o:o + cs]; o += cs
            k = bf & 0x3F
            if k in (2, 3):
                raw = lz4.decompress(raw, uncompressed_size=u)
            elif k != 0:
                raise FormatError('data block compression %d (LZMA) is not supported' % k)
            if len(raw) != u:
                raise FormatError('data block size mismatch')
            stream += raw
        self.stream = bytes(stream)
        self.trailer = data[o:]
        self.raw = data
        self.payloads = [self.stream[off:off + size] for off, size, fl, path in self.nodes]

    # compression of data blocks as used by the original
    @property
    def data_compression(self):
        return self.blocks[0][2] & 0x3F if self.blocks else 0

    def build_stream(self, payloads):
        """Decompressed data stream for the given node payloads, keeping the ORIGINAL layout: bytes before, between and
        after the nodes are copied as they were; when a node changes size, later nodes move by a multiple of 16 bytes
        (just far enough) so their alignment is kept, and the tail keeps the original length rule (none / aligned).
        -> (stream bytes, [(offset, size, flags, path)] in directory order)"""
        old = self.stream
        order = sorted(range(len(self.nodes)), key=lambda i: self.nodes[i][0])
        new_nodes = [None] * len(self.nodes)
        out = bytearray()
        shift, prev_end, prev_resized = 0, 0, False
        for k, i in enumerate(order):
            off, size, fl, path = self.nodes[i]
            pl = payloads[i]
            if off < prev_end:
                raise FormatError('overlapping nodes in the bundle directory')
            if k and prev_resized:
                shift = -(-(len(out) - off) // 16) * 16            # smallest multiple of 16 that clears the previous node
            if off + shift < len(out):
                shift += -(-(len(out) - off - shift) // 16) * 16
            new_off = off + shift
            gap_old = old[prev_end:off]
            out += gap_old if new_off - len(out) == len(gap_old) else b'\0' * (new_off - len(out))
            new_nodes[i] = (new_off, len(pl), fl, path)
            out += pl
            prev_end, prev_resized = off + size, len(pl) != size
        tail = old[prev_end:]
        if shift == 0 and not prev_resized:
            out += tail
        else:
            n = 0 if not tail else (len(old) - len(out)) % 16
            out += tail if n == len(tail) else b'\0' * n
        return bytes(out), new_nodes

    def assemble(self, payloads, forge=None, extra_trailer=b''):
        """Build bundle bytes from node payloads.
        forge: FORGE_LEN spare bytes appended to the data stream; extra_trailer: bytes appended after the last block."""
        lz4 = need_lz4()
        stream, nodes = self.build_stream(payloads)
        stream = bytearray(stream)
        if forge is not None:
            stream += forge
        comp = self.data_compression
        flag0 = self.blocks[0][2] if self.blocks else 0
        blocks, body = [], bytearray()
        if comp == 0:
            blocks.append((len(stream), len(stream), flag0)); body += stream
        else:
            chunk = 131072
            for i in range(0, len(stream), chunk):
                part = bytes(stream[i:i + chunk])
                packed = lz4.compress(part, mode='high_compression', store_size=False)
                if len(packed) < len(part):
                    blocks.append((len(part), len(packed), flag0)); body += packed
                else:
                    blocks.append((len(part), len(part), flag0 & ~0x3F)); body += part
        info = bytearray(self.info_hash)
        info += struct.pack('>I', len(blocks))
        for u, cs, bf in blocks:
            info += struct.pack('>IIH', u, cs, bf)
        info += struct.pack('>I', len(nodes))
        for off, size, fl, path in nodes:
            info += struct.pack('>qqI', off, size, fl) + path + b'\0'
        ic = self.flags & 0x3F
        cinfo = lz4.compress(bytes(info), mode='high_compression', store_size=False) if ic in (2, 3) else bytes(info)
        head = SIG + struct.pack('>I', self.version) + self.player + b'\0' + self.engine + b'\0'
        out = bytearray()
        out += head
        size_pos = len(out)
        out += struct.pack('>QIII', 0, len(cinfo), len(info), self.flags)
        if self.version >= 7:
            out += b'\0' * (_align(len(out), 16) - len(out))
        out += cinfo
        if self.flags & 0x200:
            out += b'\0' * (_align(len(out), 16) - len(out))
        out += body
        out += self.trailer + extra_trailer
        struct.pack_into('>Q', out, size_pos, len(out))
        return bytes(out), bytes(stream)


# ----------------------------------------------------------------------------- serialized file (format 22)
class Serialized:
    def __init__(self, d, strict=True):
        """strict=False: d may be just the metadata prefix (header + types + object table); no size check."""
        d = bytes(d)
        self.d = d
        ver = struct.unpack_from('>I', d, 8)[0]
        if ver != 22:
            raise FormatError('serialized file format %d (only 22 = Unity 6000.0.x is supported)' % ver)
        self.endian = '>' if d[16] else '<'
        self.file_size = struct.unpack_from('>Q', d, 24)[0]
        self.data_offset = struct.unpack_from('>Q', d, 32)[0]
        e = self.endian
        o = 48
        end = d.index(b'\0', o); self.unity_version = d[o:end].decode(); o = end + 1
        self.target = struct.unpack_from(e + 'i', d, o)[0]; o += 4
        tt = d[o]; o += 1
        n = struct.unpack_from(e + 'i', d, o)[0]; o += 4
        classes = []
        for _ in range(n):
            cid = struct.unpack_from(e + 'i', d, o)[0]; o += 4
            o += 1 + 2                       # is_stripped, script_type_index
            if cid == 114:
                o += 16
            o += 16                          # old type hash
            if tt:
                nc, sb = struct.unpack_from(e + 'ii', d, o); o += 8
                o += 32 * nc + sb
                dc = struct.unpack_from(e + 'i', d, o)[0]; o += 4 + 4 * dc
            classes.append(cid)
        cnt = struct.unpack_from(e + 'i', d, o)[0]; o += 4
        self.objects = []
        for _ in range(cnt):
            o = _align(o, 4)
            pid, start, size, tid = struct.unpack_from(e + 'qqIi', d, o)
            self.objects.append({'entry': o, 'path_id': pid, 'start': start, 'size': size,
                                 'class_id': classes[tid]})
            o += 24
        self._end = self.data_offset + max([x['start'] + x['size'] for x in self.objects] or [0])
        self.tail = b''
        if strict:
            if self._end > self.file_size or self._end > len(d):
                raise FormatError('unexpected serialized file size layout')
            self.tail = d[self._end:]                     # anything after the last object is kept as it was

    def raw(self, i):
        o = self.objects[i]
        a = self.data_offset + o['start']
        return self.d[a:a + o['size']]

    def text_assets(self):
        out = []
        for i, o in enumerate(self.objects):
            if o['class_id'] == TEXTASSET:
                name, script = parse_textasset(self.raw(i), self.endian)[:2]
                out.append((i, name, o['path_id'], len(script)))
        return out

    def with_objects(self, new_raws):
        """Copy of the serialized file where object index -> bytes in new_raws are replaced.
        Objects before the first change stay where they are; later objects move by a multiple of 16 bytes
        (so their original alignment is kept) just far enough to follow the changed object."""
        e = self.endian
        order = sorted(range(len(self.objects)), key=lambda i: self.objects[i]['start'])
        meta = bytearray(self.d[:self.data_offset])
        data = bytearray()
        shift, prev_end, prev_changed = 0, 0, False
        for i in order:
            o = self.objects[i]
            if prev_changed:                       # re-fit after a size change (may also close a gap)
                shift = -(-(prev_end - o['start']) // 16) * 16
            elif o['start'] + shift < prev_end:    # safety: never overlap
                shift += -(-(prev_end - o['start'] - shift) // 16) * 16
            if o['start'] + shift < 0:
                shift = -o['start']
            raw = new_raws.get(i, None)
            changed = raw is not None
            if raw is None:
                raw = self.raw(i)
            start = o['start'] + shift
            if start < len(data):
                raise FormatError('object layout overlap')
            data += b'\0' * (start - len(data))
            data += raw
            struct.pack_into(e + 'q', meta, o['entry'] + 8, start)
            struct.pack_into(e + 'I', meta, o['entry'] + 16, len(raw))
            prev_end, prev_changed = start + len(raw), changed and len(raw) != o['size']
        struct.pack_into('>Q', meta, 24, self.file_size + len(data) - (self._end - self.data_offset))
        return bytes(meta) + bytes(data) + self.tail


def parse_textasset(raw, endian='<'):
    n = struct.unpack_from(endian + 'I', raw, 0)[0]
    name = raw[4:4 + n].decode('utf-8', 'replace')
    off = _align(4 + n, 4)
    m = struct.unpack_from(endian + 'I', raw, off)[0]
    script = raw[off + 4:off + 4 + m]
    tail = raw[_align(off + 4 + m, 4):]
    return name, script, off, tail


def textasset_with_script(raw, new, endian='<'):
    name, script, off, tail = parse_textasset(raw, endian)
    return raw[:off] + struct.pack(endian + 'I', len(new)) + new + b'\0' * (_align(len(new), 4) - len(new)) + tail


# ----------------------------------------------------------------------------- CRC matching (GF(2) linear solve)
def solve_crc32(crc_of, want, nbytes=4):
    """Return nbytes such that crc_of(those bytes) == want. crc_of must be a CRC-32 of data containing the bytes."""
    base = crc_of(bytes(nbytes))
    cols = []
    for bit in range(nbytes * 8):
        fb = bytearray(nbytes); fb[bit // 8] = 1 << (bit % 8)
        cols.append(crc_of(bytes(fb)) ^ base)
    basis = []
    for i, c in enumerate(cols):
        m = 1 << i
        for v, vm in basis:
            if c ^ v < c:
                c ^= v; m ^= vm
        if c:
            basis.append((c, m)); basis.sort(key=lambda t: -t[0])
    t, comb = want ^ base, 0
    for v, vm in basis:
        if t ^ v < t:
            t ^= v; comb ^= vm
    if t:
        raise FormatError('CRC cannot be matched with this layout')
    fb = bytearray(nbytes)
    for i in range(nbytes * 8):
        if comb >> i & 1:
            fb[i // 8] |= 1 << (i % 8)
    if crc_of(bytes(fb)) != want:
        raise FormatError('CRC matching self-check failed')
    return bytes(fb)


def match_crc(bundle, payloads, targets, modes):
    """-> (forge, extra_trailer) so that the new bundle has the original CRC-32 under every mode in `modes`.
    data: 4 bytes of spare padding inside the data stream; file: 4 bytes appended after the last block."""
    forge = extra = None
    if 'data' in modes:
        def crc_stream(fb):
            pad = bytearray(FORGE_LEN); pad[:4] = fb
            return zlib.crc32(bundle.assemble(payloads, bytes(pad))[1])
        pad = bytearray(FORGE_LEN); pad[:4] = solve_crc32(crc_stream, targets['data'])
        forge = bytes(pad)
    if 'file' in modes:
        extra = solve_crc32(lambda fb: zlib.crc32(bundle.assemble(payloads, forge, fb)[0]), targets['file'])
    return forge, extra


# ----------------------------------------------------------------------------- containers
def looks_like_serialized(head, size):
    """True if the first bytes look like a Unity serialized file header (globalgamemanagers, resources.assets, level0 ...)."""
    if len(head) < 48 or head[:8] == SIG:
        return False
    ver = struct.unpack_from('>I', head, 8)[0]
    if not 9 <= ver <= 40:
        return False
    if ver >= 22:
        fs, off = struct.unpack_from('>Q', head, 24)[0], struct.unpack_from('>Q', head, 32)[0]
    else:
        fs, off = struct.unpack_from('>I', head, 4)[0], struct.unpack_from('>I', head, 12)[0]
    return 0 < off <= fs <= size


class PlainSerialized:
    """File-backed view of a plain serialized file: only the metadata is parsed up front and TextAssets are read from
    disk on demand, so even a huge resources.assets costs little to look into."""

    def __init__(self, path):
        self.path = path
        with open(path, 'rb') as fh:
            head = fh.read(64)
            if len(head) < 48:
                raise FormatError('too small to be a serialized file')
            ver = struct.unpack_from('>I', head, 8)[0]
            if ver != 22:
                raise FormatError('serialized file format %d (only 22 = Unity 6000.0.x is supported)' % ver)
            meta = struct.unpack_from('>Q', head, 32)[0]
            if not 0 < meta <= (64 << 20):
                raise FormatError('unreasonable metadata size %d' % meta)
            fh.seek(0)
            prefix = fh.read(meta)
        self.sf = Serialized(prefix, strict=False)
        self.types = collections.Counter(o['class_id'] for o in self.sf.objects)

    def raw(self, i):
        o = self.sf.objects[i]
        with open(self.path, 'rb') as fh:
            fh.seek(self.sf.data_offset + o['start'])
            return fh.read(o['size'])

    def text_assets(self):
        out = []
        for i, o in enumerate(self.sf.objects):
            if o['class_id'] == TEXTASSET:
                name, script = parse_textasset(self.raw(i), self.sf.endian)[:2]
                out.append((0, i, name, o['path_id'], script))
        return out

    def locate(self, path_id):
        for i, o in enumerate(self.sf.objects):
            if o['path_id'] == path_id and o['class_id'] == TEXTASSET:
                name, script = parse_textasset(self.raw(i), self.sf.endian)[:2]
                return 0, i, name, script
        return None


class Container:
    """A game file that can hold TextAssets: a UnityFS bundle or a plain serialized file."""

    def __init__(self, data):
        self.data = data
        if data[:8] == SIG:
            self.bundle = Bundle(data)
            self.sfs = {ni: Serialized(pl) for ni, (pl, node) in enumerate(zip(self.bundle.payloads, self.bundle.nodes))
                        if node[2] & 4}
        else:
            self.bundle = None
            self.sfs = {0: Serialized(data)}

    def text_assets(self):
        """-> [(node, object index, name, path_id, script)]"""
        out = []
        for ni, sf in self.sfs.items():
            for i, o in enumerate(sf.objects):
                if o['class_id'] == TEXTASSET:
                    name, script = parse_textasset(sf.raw(i), sf.endian)[:2]
                    out.append((ni, i, name, o['path_id'], script))
        return out

    def locate(self, path_id):
        for ni, sf in self.sfs.items():
            for i, o in enumerate(sf.objects):
                if o['path_id'] == path_id and o['class_id'] == TEXTASSET:
                    name, script = parse_textasset(sf.raw(i), sf.endian)[:2]
                    return ni, i, name, script
        return None


def describe_diff(a, b):
    """Short description of how two parsed bundles differ (for error messages)."""
    parts = []
    if len(a.payloads) != len(b.payloads):
        parts.append('%d vs %d nodes' % (len(a.payloads), len(b.payloads)))
    for i, (x, y) in enumerate(zip(a.payloads, b.payloads)):
        if x != y:
            parts.append('node %d content differs (%d vs %d bytes)' % (i, len(x), len(y)))
    if [n[2:] for n in a.nodes] != [n[2:] for n in b.nodes]:
        parts.append('node names/flags differ')
    if a.info_hash != b.info_hash:
        parts.append('block-info hash differs')
    if a.trailer != b.trailer:
        parts.append('trailing bytes differ')
    parts.append('stream %d vs %d bytes, node offsets %s vs %s, blocks %s vs %s' % (
        len(a.stream), len(b.stream), [n[0] for n in a.nodes], [n[0] for n in b.nodes],
        [(x[0], x[2]) for x in a.blocks][:4], [(x[0], x[2]) for x in b.blocks][:4]))
    return '; '.join(parts)


def check_untouched(before, after, repl):
    """Every object that was not meant to change must be byte-identical in the new file."""
    for ni, sf in before.sfs.items():
        nsf = after.sfs[ni]
        if len(nsf.objects) != len(sf.objects):
            raise FormatError('the number of objects changed')
        for j in range(len(sf.objects)):
            if j in repl.get(ni, {}):
                continue
            if nsf.raw(j) != sf.raw(j) or nsf.objects[j]['path_id'] != sf.objects[j]['path_id']:
                raise FormatError('an object that should not change was altered')


def apply_edits(orig, edits, modes):
    """edits {path_id: new_script_bytes}. -> (new_bytes or None if nothing differs, changes, kept_crc)
    changes = [(name, old_len, new_len)]; kept_crc = {'data': .., 'file': ..} (bundles only)."""
    c = Container(orig)
    repl = collections.defaultdict(dict)       # node -> {object index: raw}
    changes = []
    for pid, new in edits.items():
        loc = c.locate(pid)
        if loc is None:
            raise FormatError('TextAsset with PathID %d not found' % pid)
        ni, i, name, script = loc
        if new != script:
            sf = c.sfs[ni]
            repl[ni][i] = textasset_with_script(sf.raw(i), new, sf.endian)
            changes.append((name, len(script), len(new)))
    if not changes:
        return None, [], {}
    if c.bundle is None:
        newb = c.sfs[0].with_objects(repl[0])
        chk = Container(newb)
        for pid, new in edits.items():
            if chk.locate(pid)[3] != new:
                raise FormatError('re-read check failed')
        check_untouched(c, chk, repl)
        return newb, changes, {}
    b = c.bundle
    same, _ = b.assemble(b.payloads)           # safety: rebuilding the unchanged bundle must give the same content
    chk = Bundle(same)
    if (chk.payloads != b.payloads or [n[2:] for n in chk.nodes] != [n[2:] for n in b.nodes]
            or chk.info_hash != b.info_hash or chk.trailer != b.trailer):
        raise FormatError('layout self-check failed: rebuilding the unchanged bundle changes it (%s)' % describe_diff(b, chk))
    payloads = list(b.payloads)
    for ni, r in repl.items():
        payloads[ni] = c.sfs[ni].with_objects(r)
    forge = extra = None
    if modes:
        forge, extra = match_crc(b, payloads, {'data': zlib.crc32(b.stream), 'file': zlib.crc32(orig)}, modes)
    newb, stream = b.assemble(payloads, forge, extra or b'')
    chk = Container(newb)
    for pid, new in edits.items():
        if chk.locate(pid)[3] != new:
            raise FormatError('re-read check failed')
    check_untouched(c, chk, repl)
    for ni, pl in enumerate(b.payloads):
        if ni not in repl and chk.bundle.payloads[ni] != pl:
            raise FormatError('a bundle node that should not change was altered')
    kept = {'data': zlib.crc32(stream), 'file': zlib.crc32(newb)}
    return newb, changes, kept


# ----------------------------------------------------------------------------- mapping / naming
def norm_source(s):
    return s.replace('\\', '/').lstrip('/')


def resolve_source(base, rel):
    """Existing path of `rel` below base; also accepts base being the romfs folder itself."""
    for r in (rel, rel[5:] if rel.startswith('romfs/') else None):
        if r:
            p = os.path.join(base, *r.split('/'))
            if os.path.isfile(p):
                return p
    return None


def load_map(path):
    data = json.loads(open(path, 'rb').read().decode('utf-8-sig'))
    if isinstance(data, dict):
        data = data.get('TextAssets') or data.get('assets') or list(data.values())
    entries = []
    for x in data:
        if x.get('Type', 'TextAsset') != 'TextAsset':
            continue
        entries.append({'name': x['Name'], 'path_id': int(x['PathID']), 'source': norm_source(x['Source']),
                        'container': x.get('Container', ''), 'size': x.get('SourceBytes')})
    return entries


MAPPING_FILE = 'bundle_mapping.json'


def write_mapping(path, entries, base):
    """Save the entries in the same layout as TextAssets.json (Name, PathID, Source, Container, Type) plus
    SourceBytes (size of the game file when the mapping was made, used to notice outdated mappings)."""
    out, sizes = [], {}
    for e in entries:
        if e['source'] not in sizes:
            p = resolve_source(base, e['source'])
            sizes[e['source']] = os.path.getsize(p) if p else None
        out.append({'Container': e.get('container', ''), 'Name': e['name'], 'PathID': e['path_id'],
                    'Source': e['source'], 'Type': 'TextAsset', 'SourceBytes': sizes[e['source']]})
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, 'w', encoding='utf-8') as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)


def check_mapping(entries, base):
    """Warn when game files changed (or vanished) since the mapping was written."""
    srcs = {}
    for e in entries:
        srcs.setdefault(e['source'], e.get('size'))
    bad = []
    for src, size in srcs.items():
        p = resolve_source(base, src)
        if p is None:
            bad.append('%s (missing)' % src)
        elif size is not None and os.path.getsize(p) != size:
            bad.append('%s (was %d bytes, now %d bytes)' % (src, size, os.path.getsize(p)))
    if bad:
        print('  warning: %d of %d files in the mapping changed or are missing since it was made (e.g. %s)'
              % (len(bad), len(srcs), bad[0]))
        print('           if reads fail, run again with --rescan to rebuild the mapping')


def assign_files(entries):
    """Adds e['file'] (name of the unpacked file), e['primary'] (first entry with that name) and e['tag']."""
    by = collections.OrderedDict()
    for e in entries:
        by.setdefault(e['name'], []).append(e)
    for name, group in by.items():
        group[0]['primary'] = group[0]
        group[0]['tag'] = ''
        group[0]['file'] = name
        if len(group) == 1:
            continue
        comps = [g['source'].split('/') for g in group]
        common = set.intersection(*[set(c) for c in comps])
        seen = set()
        for g, c in zip(group[1:], comps[1:]):
            tag = '-'.join(x for x in c if x not in common) or 'copy'
            if tag.endswith('.bundle'):
                tag = tag[:-7]
            base, k = tag, 2
            while tag in seen:
                tag = '%s%d' % (base, k); k += 1
            seen.add(tag)
            g['primary'], g['tag'], g['file'] = group[0], tag, '%s@%s' % (name, tag)
    return by


CLASS_NAMES = {1: 'GameObject', 4: 'Transform', 21: 'Material', 23: 'MeshRenderer', 28: 'Texture2D', 33: 'MeshFilter',
               43: 'Mesh', 48: 'Shader', 49: 'TextAsset', 74: 'AnimationClip', 83: 'AudioClip', 91: 'AnimatorController',
               114: 'MonoBehaviour', 115: 'MonoScript', 128: 'Font', 142: 'AssetBundle', 213: 'Sprite',
               329: 'VideoClip', 687078895: 'SpriteAtlas'}
COMPRESSION = {0: 'none', 1: 'LZMA', 2: 'LZ4', 3: 'LZ4HC'}


def _fmt_size(n):
    for unit, k in (('GB', 1 << 30), ('MB', 1 << 20), ('KB', 1 << 10)):
        if n >= k:
            return '%.1f %s' % (n / k, unit)
    return '%d B' % n


def peek_bundle(path, size):
    """Cheap look inside a bundle: object-type counts read from the first serialized file's metadata, without reading
    or decompressing the rest. -> dict(types, read, version, header, data) or None when the quick path does not apply
    (the caller then reads the whole bundle)."""
    lz4 = need_lz4()
    try:
        with open(path, 'rb') as fh:
            head = fh.read(min(size, 8192))
            version = struct.unpack_from('>I', head, 8)[0]
            o = head.index(b'\0', 12) + 1
            o = head.index(b'\0', o) + 1
            total, csize, usize, flags = struct.unpack_from('>QIII', head, o)
            o += 20
            if version >= 7:
                o = _align(o, 16)
            if flags & 0x80 or csize > (4 << 20):
                return None
            if o + csize > len(head):
                fh.seek(0)
                head = fh.read(o + csize)
            info = head[o:o + csize]
            c = flags & 0x3F
            if c in (2, 3):
                info = lz4.decompress(info, uncompressed_size=usize)
            elif c != 0:
                return None
            n = struct.unpack_from('>I', info, 16)[0]
            p, blocks = 20, []
            for _ in range(n):
                blocks.append(struct.unpack_from('>IIH', info, p)); p += 10
            nn = struct.unpack_from('>I', info, p)[0]
            p += 4
            nodes = []
            for _ in range(nn):
                off, sz, fl = struct.unpack_from('>qqI', info, p); p += 20
                p = info.index(b'\0', p) + 1
                nodes.append((off, sz, fl))
            data_start = _align(o + csize, 16) if flags & 0x200 else o + csize
            ser = [nd for nd in nodes if nd[2] & 4]
            res = {'types': collections.Counter(), 'read': 0, 'version': version, 'header': c,
                   'data': blocks[0][2] & 0x3F if blocks else 0}
            if len(ser) > 1:
                return None                                  # several serialized files: read the whole bundle
            if not ser:
                res['read'] = data_start
                return res
            soff = ser[0][0]

            def prefix(upto):
                out, fpos = bytearray(), data_start
                for u, cs, bf in blocks:
                    if len(out) >= upto:
                        break
                    k = bf & 0x3F
                    fh.seek(fpos)
                    if k == 0:
                        out += fh.read(min(u, upto - len(out)))
                    elif k in (2, 3):
                        out += lz4.decompress(fh.read(cs), uncompressed_size=u)
                    else:
                        raise FormatError('LZMA')
                    fpos += cs
                return bytes(out)

            buf = prefix(soff + 4096)
            meta_end = struct.unpack_from('>Q', buf, soff + 32)[0]      # data offset = end of the metadata
            if meta_end > (8 << 20):
                return None
            if soff + meta_end > len(buf):
                buf = prefix(soff + meta_end)
            sf = Serialized(buf[soff:soff + meta_end], strict=False)
            res['types'] = collections.Counter(o_['class_id'] for o_ in sf.objects)
            res['read'] = min(size, data_start + soff + meta_end + 128 * 1024)
            return res
    except Exception:
        return None


def survey(root, max_size, tick=None):
    """Look at every file below root. -> (candidates [(path, rel, size, kind)], skipped [(rel, size, status, note)])
    kind is 'bundle' (UnityFS) or 'serialized' (plain serialized file such as globalgamemanagers or resources.assets)."""
    cands, skipped, seen, t0 = [], [], 0, time.time()
    for dp, dn, fn in os.walk(root):
        dn.sort()
        for f in sorted(fn):
            p = os.path.join(dp, f)
            rel = os.path.relpath(p, root).replace(os.sep, '/')
            seen += 1
            if tick:
                tick('  listing files ... %d looked at, %d Unity files found, %s elapsed | %s'
                     % (seen, len(cands), _fmt_time(time.time() - t0), rel))
            try:
                size = os.path.getsize(p)
                with open(p, 'rb') as fh:
                    head = fh.read(64)
            except OSError as e:
                skipped.append((rel, 0, 'skipped: unreadable', str(e)))
                continue
            if head[:8] == SIG:
                if size > max_size:
                    skipped.append((rel, size, 'skipped: too large',
                                    '%s is over --max-size (%s); raise --max-size to read it' % (_fmt_size(size), _fmt_size(max_size))))
                else:
                    cands.append((p, rel, size, 'bundle'))
            elif looks_like_serialized(head, size):
                cands.append((p, rel, size, 'serialized'))     # only its metadata and TextAssets are read, whatever its size
            elif rel.lower().endswith(('.ress', '.resource')):
                skipped.append((rel, size, 'skipped: not a Unity file', 'raw resource data (.resS/.resource) - no TextAssets in it'))
            else:
                skipped.append((rel, size, 'skipped: not a Unity file',
                                'neither a UnityFS bundle nor a serialized file (starts with %s)' % head[:8].hex()))
    return cands, skipped


def describe_container(c):
    """-> (short description, object-type counter) for a parsed bundle."""
    b = c.bundle
    types = collections.Counter()
    for sf in c.sfs.values():
        for o in sf.objects:
            types[CLASS_NAMES.get(o['class_id'], 'class %d' % o['class_id'])] += 1
    desc = 'UnityFS v%d, header %s, data %s, %d objects' % (
        b.version, COMPRESSION.get(b.flags & 0x3F, '?'), 'uncompressed' if b.data_compression == 0 else
        COMPRESSION.get(b.data_compression, '?'), sum(types.values()))
    return desc, types


def scan_entries(base, max_size, progress, names=None, log=None):
    """Find TextAssets by opening every bundle below base, printing one line per bundle read.
    -> entries (source relative to base). `log`: write scan_log.xlsx there (one row per file looked at)."""
    tick = Ticker(progress != 'off')
    print('Step 1/2: listing the files under %s ...' % base)
    cands, skipped = survey(base, max_size, tick)
    tick.done()
    others = [x for x in skipped if x[2] == 'skipped: not a Unity file']
    n_plain = sum(1 for c in cands if c[3] == 'serialized')
    big = [x for x in skipped if x[2] == 'skipped: too large']
    print('Step 2/2: reading Unity bundles up to %s%s' % (_fmt_size(max_size), '' if names is None else ' (looking for %d names)' % len(names)))
    print('  %d files: %d UnityFS bundles and %d plain serialized files (globalgamemanagers, resources.assets ...) to read, '
          '%d other files ignored, %d bundles skipped as too large'
          % (len(cands) + len(skipped), len(cands) - n_plain, n_plain, len(others), len(big)))
    for rel, size, st, note in big[:15]:
        print('    too large: %s (%s)' % (rel, _fmt_size(size)))
    if len(big) > 15:
        print('    ... and %d more (all in the scan log)' % (len(big) - 15))
    if big:
        print('    -> assets inside those bundles are NOT found; raise --max-size if they might hold what you need')
    pr = Progress('Reading files', len(cands), progress, name_width=min(100, max([len(c[1]) for c in cands] + [10])),
                  persistent=True)
    out, rows, failed, empty = [], [], [], 0
    for rel, size, st, note in skipped:
        rows.append({'bundle': rel, 'status': st, 'size_bytes': size, 'note': note})
    quick_skips = 0
    for p, rel, size, kind in cands:
        t0 = time.time()
        row = {'bundle': rel, 'size_bytes': size}
        pr.begin(rel, '%9s  reading ...' % _fmt_size(size))
        if kind == 'serialized':                                        # plain serialized file: metadata + TextAssets only
            try:
                ps = PlainSerialized(p)
                ta = ps.text_assets()
            except Exception as e:
                reason = str(e) if isinstance(e, FormatError) else (
                    'could not parse the serialized file (%s: %s)' % (type(e).__name__, e))
                failed.append((rel, reason))
                row.update(status='FAILED', note=reason, seconds=round(time.time() - t0, 3))
                rows.append(row)
                pr.step(rel, '%9s  FAILED: %s' % (_fmt_size(size), reason))
                continue
            types = collections.Counter({CLASS_NAMES.get(k, 'class %d' % k): v for k, v in ps.types.items()})
            objs = ', '.join('%s x%d' % kv for kv in types.most_common(6))
            for x in ta:
                if names is None or x[2] in names:
                    out.append({'name': x[2], 'path_id': x[3], 'source': rel, 'container': '', 'bytes': len(x[4])})
            if ta:
                shown = ', '.join(x[2] + ('*' if names is not None and x[2] in names else '') for x in ta[:8]) + (' ...' if len(ta) > 8 else '')
                detail = '%9s  OK  plain file: %d TextAsset%s: %s' % (_fmt_size(size), len(ta), '' if len(ta) == 1 else 's', shown)
            else:
                empty += 1
                detail = '%9s  OK  plain file, no TextAsset (contains: %s)' % (_fmt_size(size), objs or 'nothing')
            row.update(status='ok' if ta else 'ok (no TextAsset)', objects=objs, text_assets=', '.join(x[2] for x in ta),
                       note='plain serialized file (format 22), %d objects' % sum(types.values()), seconds=round(time.time() - t0, 3))
            rows.append(row)
            pr.step(rel, detail)
            continue
        quick = peek_bundle(p, size)
        if quick is not None and quick['types'].get(TEXTASSET, 0) == 0:       # no TextAsset objects: nothing more to read
            quick_skips += 1
            types = collections.Counter({CLASS_NAMES.get(k, 'class %d' % k): v for k, v in quick['types'].items()})
            objs = ', '.join('%s x%d' % kv for kv in types.most_common(6))
            empty += 1
            row.update(status='ok (no TextAsset)', objects=objs, seconds=round(time.time() - t0, 3),
                       note='UnityFS v%d, header %s, data %s, %d objects; quick check read %s of %s' % (
                           quick['version'], COMPRESSION.get(quick['header'], '?'),
                           'uncompressed' if quick['data'] == 0 else COMPRESSION.get(quick['data'], '?'), sum(types.values()),
                           _fmt_size(quick['read']), _fmt_size(size)))
            rows.append(row)
            pr.step(rel, '%9s  OK  no TextAsset (contains: %s)  [quick check: read %s]'
                    % (_fmt_size(size), objs or 'nothing', _fmt_size(quick['read'])))
            continue
        try:
            c = Container(open(p, 'rb').read())
            ta = c.text_assets()
            desc, types = describe_container(c)
        except Exception as e:
            reason = str(e) if isinstance(e, FormatError) else (
                'could not parse the bundle (%s: %s) - file damaged, encrypted/obfuscated, or an unsupported variant'
                % (type(e).__name__, e))
            failed.append((rel, reason))
            row.update(status='FAILED', note=reason, seconds=round(time.time() - t0, 3))
            rows.append(row)
            pr.step(rel, '%9s  FAILED: %s' % (_fmt_size(size), reason))
            continue
        hit = [(n, pid, len(sc)) for ni, i, n, pid, sc in ta if names is None or n in names]
        for n, pid, ln in hit:
            out.append({'name': n, 'path_id': pid, 'source': rel, 'container': '', 'bytes': ln})
        objs = ', '.join('%s x%d' % kv for kv in types.most_common(6))
        if ta:
            shown = ', '.join(x[2] + ('*' if names is not None and x[2] in names else '') for x in ta[:8]) + (' ...' if len(ta) > 8 else '')
            detail = '%9s  OK  %d TextAsset%s: %s' % (_fmt_size(size), len(ta), '' if len(ta) == 1 else 's', shown)
        else:
            empty += 1
            detail = '%9s  OK  no TextAsset (contains: %s)' % (_fmt_size(size), objs or 'nothing')
        row.update(status='ok' if ta else 'ok (no TextAsset)', note=desc, objects=objs,
                   text_assets=', '.join(x[2] for x in ta), seconds=round(time.time() - t0, 3))
        rows.append(row)
        pr.step(rel, detail)
    pr.finish('%d TextAssets %s | %d files read OK (%d without TextAssets, %d of those only peeked at), %d failed | %d files skipped (%d not bundles, %d too large)'
              % (len(out), 'matched' if names is not None else 'found', len(cands) - len(failed), empty, quick_skips,
                 len(failed), len(skipped), len(others), len(big)))
    if failed:
        print('  bundles that could not be read:')
        for rel, reason in failed[:20]:
            print('    %s -> %s' % (rel, reason))
        if len(failed) > 20:
            print('    ... and %d more (see the scan log)' % (len(failed) - 20))
    if log:
        cols = ['bundle', 'status', 'size_bytes', 'note', 'objects', 'text_assets', 'seconds']
        try:
            write_xlsx(log, cols, rows, sheet='scan log', widths={'bundle': 80, 'status': 22, 'size_bytes': 12, 'note': 70,
                                                                  'objects': 50, 'text_assets': 50, 'seconds': 9})
            print('  scan log (one row per file looked at): %s' % log)
        except OSError as e:
            print('  could not write the scan log %s (%s)' % (log, e))
    return out


# ----------------------------------------------------------------------------- scanning helpers (index mode)
def find_bundles(root, max_size):
    out = []
    for dp, dn, fn in os.walk(root):
        for f in sorted(fn):
            p = os.path.join(dp, f)
            try:
                if os.path.getsize(p) > max_size:
                    continue
                with open(p, 'rb') as fh:
                    if fh.read(8) != SIG:
                        continue
            except OSError:
                continue
            out.append(p)
    return sorted(out)


def bundle_text_assets(path):
    return [(n, pid, len(sc)) for ni, i, n, pid, sc in Container(open(path, 'rb').read()).text_assets()]


def load_index(path):
    idx = []
    for r in read_xlsx(path, ('bundle', 'asset', 'path_id'))[1]:
        idx.append({'name': r['asset'], 'path_id': int(r['path_id']), 'source': r['bundle'], 'container': ''})
    return idx


# ----------------------------------------------------------------------------- commands
def cmd_index(a):
    print('bundle_tool index: %s -> %s' % (a.bundle_dir, a.output))
    log = a.scan_log or os.path.join(os.path.dirname(os.path.abspath(a.output)), 'scan_log.xlsx')
    entries = scan_entries(a.bundle_dir, a.max_size, a.progress, None, log)
    rows = [{'bundle': e['source'], 'asset': e['name'], 'path_id': str(e['path_id']), 'bytes': e['bytes']} for e in entries]
    write_xlsx(a.output, ['bundle', 'asset', 'path_id', 'bytes'], rows, sheet='index',
               widths={'bundle': 70, 'asset': 28, 'path_id': 22, 'bytes': 10})
    print('index: %d TextAssets in %d bundles -> %s' % (len(rows), len({r['bundle'] for r in rows}), a.output))


def scan_log_path(a):
    if getattr(a, 'scan_log', None):
        return a.scan_log
    out = getattr(a, 'out_dir', None)
    return os.path.join(out, 'scan_log.xlsx') if out else None


def find_mapping(a):
    """-> (mapping file, found_automatically). --map wins; otherwise the mapping written by an earlier unpack/repack
    is used (in the unpack output folder, the patched-files folder, or the current folder) unless --rescan."""
    if getattr(a, 'map', None):
        return a.map, False
    if getattr(a, 'index', None) or getattr(a, 'rescan', False):
        return None, False
    cands = []
    if a.cmd == 'unpack':
        cands.append(os.path.join(a.out_dir, MAPPING_FILE))
    elif a.cmd == 'repack':
        cands += [os.path.join(a.patched_dir, MAPPING_FILE), os.path.join(os.getcwd(), MAPPING_FILE)]
    for c in cands:
        if os.path.isfile(c):
            return c, True
    return None, False


def get_entries(a, base, extra_names=None):
    """Entries from a mapping file, an index, or by scanning; plus a scan for names the mapping does not know."""
    mp, auto = find_mapping(a)
    if mp:
        entries = load_map(mp)
        print('mapping file %s%s: %d TextAssets in %d files' % (
            mp, ' (found automatically; --rescan scans again)' if auto else '', len(entries), len({e['source'] for e in entries})))
        check_mapping(entries, base)
    elif getattr(a, 'index', None):
        entries = load_index(a.index)
        print('index %s: %d TextAssets' % (a.index, len(entries)))
    else:
        names = set(n.split('@')[0] for n in extra_names) if extra_names else None
        if names:
            print('no mapping file: the %d expected/patched names limit what the scan collects' % len(names))
        entries = scan_entries(base, a.max_size, a.progress, names, scan_log_path(a))
        a.scanned = True
        extra_names = None
    if extra_names:
        known = {e['name'] for e in entries}
        missing = sorted(set(extra_names) - known)
        if missing:
            print('%d names are not in the mapping (%s%s) - scanning %s for them'
                  % (len(missing), ', '.join(missing[:6]), ' ...' if len(missing) > 6 else '', base))
            entries += scan_entries(base, a.max_size, a.progress, set(missing), scan_log_path(a))
            a.scanned = True
    return entries


def read_script(base, e, cache):
    """-> (script bytes or None, problem or None)"""
    p = resolve_source(base, e['source'])
    if p is None:
        return None, 'file not found'
    if p not in cache:
        cache.clear()                                   # keep one container in memory at a time
        try:
            with open(p, 'rb') as fh:
                is_bundle = fh.read(8) == SIG
            cache[p] = Container(open(p, 'rb').read()) if is_bundle else PlainSerialized(p)
        except Exception as ex:
            cache[p] = ex
    c = cache[p]
    if isinstance(c, Exception):
        return None, 'unreadable: %s' % c
    loc = c.locate(e['path_id'])
    if loc is None:
        return None, 'PathID not found in file'
    return loc[3], ('name in file is %s' % loc[2]) if loc[2] != e['name'] else None


def cmd_unpack(a):
    need_lz4()
    print('bundle_tool unpack: %s -> %s' % (a.game_dir, a.out_dir))
    extra = None
    if a.expect:
        extra = [f for f in os.listdir(a.expect) if os.path.isfile(os.path.join(a.expect, f))]
    entries = get_entries(a, a.game_dir, extra)
    os.makedirs(a.out_dir, exist_ok=True)
    # Pass 1: read every entry. Entries that do not exist in their file (stale mapping entries, e.g. a phantom copy)
    # must not take part in naming the files, so names are assigned only after everything has been read.
    pr = Progress('Unpacking', len(entries), a.progress, name_width=min(40, max([len(e['name']) for e in entries] + [24])))
    read, cache = [], {}
    for e in entries:
        sp_ = resolve_source(a.game_dir, e['source'])
        pr.begin(e['name'], 'reading %s ...' % (_fmt_size(os.path.getsize(sp_)) if sp_ else e['source']))
        script, problem = read_script(a.game_dir, e, cache)
        read.append((e, script, problem))
        if script is None:
            pr.step(e['name'], 'SKIPPED: %s (%s)' % (problem, e['source']))
        else:
            pr.step(e['name'], '%d bytes <- %s%s' % (len(script), e['source'].split('/')[-1], (', note: ' + problem) if problem else ''))
    good = [(e, sc, pb) for e, sc, pb in read if sc is not None]
    dropped = [(e, pb) for e, sc, pb in read if sc is None]
    assign_files([e for e, _, _ in good])
    mpath = a.save_mapping or os.path.join(a.out_dir, MAPPING_FILE)
    write_mapping(mpath, [e for e, _, _ in good], a.game_dir)
    # Pass 2: write the files
    rows, written, same, primary_bytes = [], 0, 0, {}
    for e, script, problem in good:
        row = {'file': e['file'], 'name': e['name'], 'source': e['source'], 'path_id': str(e['path_id']),
               'bytes': len(script), 'sha1': hashlib.sha1(script).hexdigest(), 'same_as': '', 'status': problem or 'ok'}
        if e['primary'] is e:
            primary_bytes[e['name']] = script
        if e['primary'] is not e and primary_bytes.get(e['name']) == script:
            row['same_as'] = e['primary']['file']
            same += 1
        else:
            open(os.path.join(a.out_dir, e['file']), 'wb').write(script)
            written += 1
        rows.append(row)
    for e, pb in dropped:
        rows.append({'file': '', 'name': e['name'], 'source': e['source'], 'path_id': str(e['path_id']), 'bytes': '', 'sha1': '',
                     'same_as': '', 'status': ('stale mapping entry: ' if pb == 'PathID not found in file' else '') + str(pb)})
    write_xlsx(os.path.join(a.out_dir, 'unpack_manifest.xlsx'),
               ['file', 'name', 'source', 'path_id', 'bytes', 'sha1', 'same_as', 'status'], rows, sheet='unpack manifest',
               widths={'file': 30, 'name': 24, 'source': 80, 'path_id': 22, 'sha1': 42, 'same_as': 24, 'status': 28})
    print('mapping saved: %s (%d TextAssets in %d files) - repack finds it automatically; no need to scan again'
          % (mpath, len(good), len({e['source'] for e, _, _ in good})))
    pr.finish('%d files written, %d identical copies not written separately, %d entries skipped' % (written, same, len(dropped)))
    stale = [(e, pb) for e, pb in dropped if pb == 'PathID not found in file']
    if stale:
        print('  %d mapping entries do not exist in their game file (stale - ignored and left out of the saved mapping):' % len(stale))
        for e, pb in stale[:12]:
            print('    %s: PathID %d is not in %s' % (e['name'], e['path_id'], e['source']))
        if len(stale) > 12:
            print('    ... and %d more' % (len(stale) - 12))
    other = [(e, pb) for e, pb in dropped if pb != 'PathID not found in file']
    for e, pb in other[:12]:
        print('  could not read %s from %s: %s' % (e['name'], e['source'], pb))
    groups = collections.OrderedDict()
    for (e, sc, pb), row in zip(good, rows):
        groups.setdefault(e['name'], []).append((e, row))
    multi = {n: g for n, g in groups.items() if len(g) > 1}
    if multi:
        print('  Names that exist in several files (%d):' % len(multi))
        for n, g in multi.items():
            for k, (e, row) in enumerate(g):
                if e['primary'] is e:
                    what = 'main copy -> %s' % e['file']
                elif row['same_as']:
                    what = 'identical to %s (patched together with it)' % row['same_as']
                else:
                    what = '!! DIFFERENT content -> %s: patched only if this file is supplied (mesg_tool repack lets it inherit the ' \
                           'main file\'s translations for identical lines)' % e['file']
                print('    %-16s %-50s %s' % (n if k == 0 else '', e['source'], what))


def cmd_repack(a):
    need_lz4()
    patched = {f: os.path.join(a.patched_dir, f) for f in sorted(os.listdir(a.patched_dir))
               if os.path.isfile(os.path.join(a.patched_dir, f)) and not f.lower().endswith(('.xlsx', '.tmp'))
               and not f.startswith('~$') and f != MAPPING_FILE}
    print('bundle_tool repack: %d patched files from %s, game files in %s -> %s'
          % (len(patched), a.patched_dir, a.bundle_dir, a.out_dir))
    names = {f.split('@')[0] for f in patched}
    entries = get_entries(a, a.bundle_dir, names)
    # an entry that does not exist in its file (stale mapping entry, e.g. a phantom copy) must not become the main copy
    n_by_name = collections.Counter(e['name'] for e in entries)
    cache0, kept, stale = {}, [], []
    for e in entries:
        if e['name'] in names and n_by_name[e['name']] > 1:
            sc0, pb0 = read_script(a.bundle_dir, e, cache0)
            if sc0 is None and pb0 == 'PathID not found in file':
                stale.append(e)
                continue
        kept.append(e)
    for e in stale:
        print('  note: mapping entry %s in %s does not exist there (stale) - ignored' % (e['name'], e['source']))
    entries = kept
    by = assign_files(entries)
    if getattr(a, 'scanned', False):
        mpath = a.save_mapping or os.path.join(a.patched_dir, MAPPING_FILE)
        write_mapping(mpath, entries, a.bundle_dir)
        print('mapping saved: %s (next repack skips the scan)' % mpath)
    cache = {}
    jobs = collections.OrderedDict()                # source -> {path_id: (file, bytes)}
    missing, notes = [], []
    for f, pth in patched.items():
        name, _, tag = f.partition('@')
        if name not in by:
            missing.append(f); continue
        group = by[name]
        data = open(pth, 'rb').read()
        if tag:
            targets = [g for g in group if g['tag'] == tag]
            if not targets:
                notes.append('%s: no copy with tag "%s" (tags: %s)' % (f, tag, ', '.join(g['tag'] or '-' for g in group)))
                continue
        else:
            first = group[0]
            targets = [first]
            if len(group) > 1:
                ref, prob = read_script(a.bundle_dir, first, cache)
                for g in group[1:]:
                    sc, prob = read_script(a.bundle_dir, g, cache)
                    if sc is None:
                        notes.append('%s: the copy in %s could not be read (%s) - not touched' % (f, g['source'], prob))
                    elif sc == ref:
                        targets.append(g)
                    elif '%s@%s' % (name, g['tag']) not in patched:
                        notes.append('%s: copy in %s has different content - not touched (supply %s@%s to patch it)'
                                     % (f, g['source'], name, g['tag']))
        for g in targets:
            jobs.setdefault(g['source'], {})[g['path_id']] = (f, data)
    modes = {'both': ('data', 'file'), 'data': ('data',), 'file': ('file',), 'none': ()}[a.match_crc]
    os.makedirs(a.out_dir, exist_ok=True)
    dup_rows, shown = [], False
    for name in sorted(names):
        group = by.get(name, [])
        if len(group) < 2:
            continue
        if not shown:
            print('  Names that exist in several files:')
            shown = True
        for k, g in enumerate(group):
            cov = jobs.get(g['source'], {}).get(g['path_id'])
            fname = '%s@%s' % (name, g['tag']) if g['tag'] else name
            status = ('patched from %s' % cov[0]) if cov else '!! NOT PATCHED - supply %s' % fname
            print('    %-16s %-50s %s' % (name if k == 0 else '', g['source'], status))
            if not cov:
                dup_rows.append((g['source'], name, '', '', '', '', 'NOT PATCHED: no patched file for this copy (%s)' % fname))
    pr = Progress('Repacking', len(jobs), a.progress, name_width=min(50, max([len(k.split('/')[-1]) for k in jobs] + [24])))
    report, manifest = [], []
    done = unchanged = failed = 0
    for src, edits in jobs.items():
        p = resolve_source(a.bundle_dir, src)
        label = src.split('/')[-1]
        pr.begin(label, 'patching %s ...' % (_fmt_size(os.path.getsize(p)) if p else '?'))
        if p is None:
            failed += 1; report.append((src, '', '', '', '', '', 'ERROR: file not found'))
            pr.step(label, 'FAILED: file not found'); continue
        try:
            orig = open(p, 'rb').read()
            newb, changes, kept = apply_edits(orig, {pid: d for pid, (f, d) in edits.items()}, modes)
            if newb is None:
                unchanged += 1; pr.step(label, 'unchanged - skipped'); continue
            dst = os.path.join(a.out_dir, *src.split('/'))
            os.makedirs(os.path.dirname(dst), exist_ok=True)
            open(dst, 'wb').write(newb)
            for pid, (f, d) in edits.items():
                manifest.append((src, pid, f, len(d)))
            for name, ol, nl in changes:
                report.append((src, name, ol, nl, len(orig), len(newb),
                               'CRC data %08X file %08X' % (kept['data'], kept['file']) if kept else 'n/a'))
            done += 1
            pr.step(label, '%s %d -> %d bytes%s' % (changes[0][0], changes[0][1], changes[0][2],
                                                  (' +%d more' % (len(changes) - 1)) if len(changes) > 1 else ''))
        except Exception as ex:
            failed += 1
            report.append((src, ','.join(f for f, d in edits.values()), '', '', '', '', 'ERROR: %s' % ex))
            pr.step(label, 'FAILED: %s' % ex)
    report.extend(dup_rows)
    rcols = ['source', 'asset', 'text_bytes_old', 'text_bytes_new', 'file_bytes_old', 'file_bytes_new', 'crc32_kept']
    write_xlsx(os.path.join(a.out_dir, 'bundle_report.xlsx'), rcols, [dict(zip(rcols, r)) for r in report],
               sheet='bundle report', widths={'source': 80, 'asset': 26, 'crc32_kept': 34})
    mcols = ['source', 'path_id', 'patched_file', 'text_bytes']
    write_xlsx(os.path.join(a.out_dir, 'repack_manifest.xlsx'), mcols,
               [dict(zip(mcols, (src, str(pid), f, n))) for src, pid, f, n in manifest], sheet='repack manifest',
               widths={'source': 80, 'path_id': 22, 'patched_file': 30})
    pr.finish('%d files written, %d unchanged, %d failed' % (done, unchanged, failed))
    for n in notes:
        print('  note:', n)
    if missing:
        print('  no location known for %d patched files: %s%s' % (len(missing), ', '.join(missing[:8]), ' ...' if len(missing) > 8 else ''))
        print('  (they are not in the mapping and were not found by scanning; check --max-size and the game dir)')
    if failed:
        sys.exit(1)


def cmd_verify(a):
    patched = {f: os.path.join(a.patched_dir, f) for f in os.listdir(a.patched_dir)
               if os.path.isfile(os.path.join(a.patched_dir, f))}
    mpath = os.path.join(a.out_dir, 'repack_manifest.xlsx')
    up = None
    if a.deep:
        try:
            import UnityPy, warnings
            warnings.filterwarnings('ignore')
            UnityPy.config.FALLBACK_UNITY_VERSION = a.unity_version
            up = UnityPy
        except ImportError:
            sys.exit('--deep needs UnityPy:  pip install UnityPy')
    if os.path.exists(mpath):
        rows = read_xlsx(mpath, ('source', 'path_id', 'patched_file'))[1]
        by = collections.OrderedDict()
        for r in rows:
            by.setdefault(r['source'], []).append(r)
        print('bundle_tool verify: %d files from repack_manifest.xlsx in %s' % (len(by), a.out_dir))
        pr = Progress('Verifying', len(by), a.progress)
        ok = bad = 0
        for src, rs in by.items():
            try:
                p = os.path.join(a.out_dir, *src.split('/'))
                c = Container(open(p, 'rb').read())
                for r in rs:
                    want = open(patched[r['patched_file']], 'rb').read()
                    loc = c.locate(int(r['path_id']))
                    if loc is None or loc[3] != want:
                        raise FormatError('%s differs from %s' % (r['path_id'], r['patched_file']))
                if up is not None:
                    env = up.load(p)
                    got = {}
                    for obj in env.objects:
                        if obj.type.name == 'TextAsset':
                            raw = obj.get_raw_data()
                            n = struct.unpack_from('<I', raw, 0)[0]
                            o = _align(4 + n, 4)
                            m = struct.unpack_from('<I', raw, o)[0]
                            got[obj.path_id] = raw[o + 4:o + 4 + m]
                    for r in rs:
                        if got.get(int(r['path_id'])) != open(patched[r['patched_file']], 'rb').read():
                            raise FormatError('UnityPy reads different content for %s' % r['patched_file'])
                ok += 1
                pr.step(src.split('/')[-1], 'OK (%s)' % ', '.join(r['patched_file'] for r in rs))
            except Exception as ex:
                bad += 1
                pr.step(src.split('/')[-1], 'FAILED: %s' % ex)
        pr.finish('%d OK, %d failed' % (ok, bad))
        if bad:
            sys.exit(1)
        return
    files = find_bundles(a.out_dir, a.max_size)
    print('bundle_tool verify: %d bundles in %s against %s' % (len(files), a.out_dir, a.patched_dir))
    pr = Progress('Verifying', len(files), a.progress)
    ok = bad = 0
    for p in files:
        rel = os.path.relpath(p, a.out_dir).replace(os.sep, '/')
        try:
            names = []
            for ni, i, name, pid, sc in Container(open(p, 'rb').read()).text_assets():
                names.append(name)
                if name in patched and sc != open(patched[name], 'rb').read():
                    raise FormatError('%s differs from the patched file' % name)
            ok += 1
            pr.step(rel, 'OK (%s)' % ', '.join(names))
        except Exception as ex:
            bad += 1
            pr.step(rel, 'FAILED: %s' % ex)
    pr.finish('%d OK, %d failed' % (ok, bad))
    if bad:
        sys.exit(1)


def cmd_crc(a):
    for p in a.bundles:
        d = open(p, 'rb').read()
        b = Bundle(d)
        print('%s\n   whole file         CRC32 %08X\n   decompressed data   CRC32 %08X  (%d bytes, %s)' % (
            p, zlib.crc32(d), zlib.crc32(b.stream), len(b.stream),
            'uncompressed blocks' if b.data_compression == 0 else 'LZ4 blocks'))


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument('--progress', choices=['auto', 'bar', 'lines', 'off'], default='auto')
    common.add_argument('--scan-log', help='where to write scan_log.xlsx (default: next to the output)')
    common.add_argument('--max-size', type=int, default=8 * 1024 * 1024,
                        help='ignore bundles larger than this many bytes when scanning (default 8 MB)')
    sp = ap.add_subparsers(dest='cmd', required=True)
    i = sp.add_parser('index', parents=[common]); i.add_argument('bundle_dir'); i.add_argument('-o', '--output', default='index.xlsx')
    u = sp.add_parser('unpack', parents=[common]); u.add_argument('game_dir'); u.add_argument('out_dir')
    u.add_argument('--map', help='TextAssets.json mapping file'); u.add_argument('--index')
    u.add_argument('--rescan', action='store_true', help='ignore a mapping written earlier and scan the folder again')
    u.add_argument('--save-mapping', help='where to save the mapping (default: <out_dir>/bundle_mapping.json)')
    u.add_argument('--expect', help='folder with the files you expect (e.g. your extracted TextAsset folder); names missing '
                                    'from the mapping are searched for by scanning')
    r = sp.add_parser('repack', parents=[common]); r.add_argument('bundle_dir', help='game dir (with --map) or bundle dir')
    r.add_argument('patched_dir'); r.add_argument('out_dir')
    r.add_argument('--map', help='TextAssets.json mapping file'); r.add_argument('--index')
    r.add_argument('--rescan', action='store_true', help='ignore a mapping written earlier and scan the folder again')
    r.add_argument('--save-mapping', help='where to save the mapping when a scan was needed (default: <patched_dir>/bundle_mapping.json)')
    r.add_argument('--match-crc', choices=['both', 'data', 'file', 'none'], default='both')
    v = sp.add_parser('verify', parents=[common]); v.add_argument('out_dir'); v.add_argument('patched_dir')
    v.add_argument('--deep', action='store_true'); v.add_argument('--unity-version', default='6000.0.28f1')
    c = sp.add_parser('crc', parents=[common]); c.add_argument('bundles', nargs='+')
    a = ap.parse_args()
    try:
        {'index': cmd_index, 'unpack': cmd_unpack, 'repack': cmd_repack, 'verify': cmd_verify, 'crc': cmd_crc}[a.cmd](a)
    except FormatError as e:
        sys.exit('error: %s' % e)
    except (OSError, ValueError) as e:          # missing/unreadable files, broken JSON/xlsx input
        sys.exit('error: %s' % e)


if __name__ == '__main__':
    main()

#!/usr/bin/env python3
"""
mesg_tool.py - extract / repack / verify / manifest for the game's "MESG" text tables.

Pure standard library (Python 3.8+).

  extract   <src_dir> <table_dir> [--fresh] [--speakers my.xlsx | --no-speakers]
  repack    <src_dir> <table_dir> <out_dir> [--allow-mismatch] [--no-pronoun-system] [--ignore-token TOKEN]
            [--require-japanese-match] [--max-lines 3] [--reject-too-long] [--line-exempt NAME]
  check     <table_dir> [--max-lines 3] [-o line_check.xlsx]   translations with more lines than the dialogue box fits
  explain   <src_dir> <table_dir> <file> <id> [--patched DIR]   what happens to one row, and what the patched file holds
  verify    <src_dir>
  manifest  <src_dir> <manifest.xlsx>

  <table_dir> holds one Excel file per game file (COM_001_ja.xlsx ...). Tables, reports and the manifest are all .xlsx.

  every command also accepts  --progress {auto,bar,lines,off}   (default: auto)

Speaker labels for the story files (COM/STL/YEE/RAN/REG/DIL/END/OPN/LIV/VAL/YEB/LEA/ODR) are built in and are
filled in by `extract` automatically. They are inferred, not read from the game: see the speaker_confidence column.

File format (little-endian)
  0x00  'MESG'
  0x04  u32  total file size
  0x08  8 bytes zero
  0x10  u16  header size (0x18)   0x12 u16 category id   0x14 u32 entry count
  0x18  16 bytes (01 01 00 ... 00)
  0x28  count * (u32 id, u32 absolute offset)
  ....  strings, each terminated by one 0x00, back to back.
        A string's extent is offset[i] .. offset[i+1] (NOT "up to the next NUL":
        control-code payloads can legitimately contain 0x00 bytes).

Inline control codes (0xFF <code> <payload>), payload length by code:
  01:4  02:0  03:2  04:0  0F:2  10:0  11:2
They are shown in the spreadsheet as {{01:FFD6910D}} {{02}} {{03:1C00}} ... and must be
kept exactly as they are in the translation.

The Japanese column is never read back on repack; original bytes are reused for
every row whose `translation` cell is empty, so the source text cannot be damaged.
"""
import argparse, base64, collections, json, os, re, shutil, struct, sys, time, zipfile, zlib

HEADER_LEN = 0x28
CTRL_LEN = {0x01: 4, 0x02: 0, 0x03: 2, 0x04: 0, 0x0F: 2, 0x10: 0, 0x11: 2}
START_END = {'01': '02', '03': '04', '0F': '10'}
TOKEN_RE = re.compile(r'\{\{(?:[0-9A-F]{2}(?::[0-9A-F]+)?|RAW:[0-9A-F]{2})\}\}')
LOCK_RE = re.compile(r'\{\{[^{}\n]*\}\}|\$\[[^\]\n]*\]|\$\([^)\n]*\)|<[^<>\n]{1,60}>')
# Files that hold UI / system text, not dialogue: the dialogue-box line limit does not apply to them.
# Everything else (COM_*, STL_*, YEE_*, RAN_*, REG_*, DIL, END, OPN, LIV, VAL, YEB, LEA, ODR ...) is checked as dialogue.
LINE_EXEMPT = {
    'CharacterName_ja', 'CsAdvTitle_ja', 'Music_TWC_main_ja', 'UIAdventure_ja', 'UIAudition_ja', 'UIBooking_ja',
    'UICommon_ja', 'UICommunication_ja', 'UIContents_DLC001_ja', 'UIContents_DLC002_ja', 'UIContents_DLC003_ja',
    'UIContents_DLC004_ja', 'UIFacility_ja', 'UIFinancialStatement_ja', 'UIFunding_ja', 'UIHistory_ja', 'UILive_ja',
    'UILiveResult_ja', 'UIManagement_ja', 'UIMember_ja', 'UIMemberViewer_ja', 'UIMemoryViewer_ja', 'UIMenu_ja',
    'UIPrepare_ja', 'UIPresent_ja', 'UIQuest_ja', 'UISponsor_ja', 'UITitle_ja'}
DEFAULT_MAX_LINES = 3                  # the dialogue box shows 3 lines


def line_exempt(fname, extra=()):
    base = fname.split('@')[0]
    return base in LINE_EXEMPT or base in extra


def count_lines(text):
    return len(text.replace('\r\n', '\n').replace('\r', '\n').split('\n'))


def unlisted_ui(names, extra=()):
    """UI-looking files that are NOT exempt (checked as dialogue because they are not on the exempt list)."""
    return sorted(n for n in names if n.split('@')[0].startswith('UI') and not line_exempt(n, extra))


MAPPING_FILE = 'bundle_mapping.json'      # written by bundle_tool unpack; repack carries it along
TABLE_COLS = ['id', 'kind', 'speaker', 'speaker_confidence', 'japanese', 'translation', 'notes']
COL_WIDTH = {'id': 9, 'kind': 9, 'speaker': 16, 'speaker_confidence': 11, 'japanese': 62, 'translation': 62, 'notes': 26}
COL_STYLE = {'id': 'num', 'kind': 'text', 'speaker': 'text', 'speaker_confidence': 'text',
             'japanese': 'grey', 'translation': 'input', 'notes': 'wrap'}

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


# Built-in speaker map (generated; do not edit by hand): zlib+base85 JSON {names, files:{name:{m:method, c:codes}}}
# codes = 2 characters per string, in file order: speaker index (base-62 digit) + confidence (h/m/l/-).
_SPEAKER_BLOB = (  # @@BLOB@@
    'c-ozPYp-<6QQlv%&L<+-(mC6n?is$3U`0sAL>M8VC_;PBo>{%-?V8zhdnJVY#V1!H>|BT-!p0#1MIi}Elproj!jC!e?O$Y7Jx^8l'
    'n!OLq%RAchuIbg+>h9|5y8ik{`$yTFKl<sv|ItTZ{OB8B|HfzE`k$YD`um@KI(`3BP5G5?{L)u{etP)qTmRY8|I=rm{@(P~QvUq2'
    'Z~f(GpMLt;r~gKOe)=2s^M8N#=^uUe>3?9#r~gG$zV)Y{efl3+N{j!dCH~ozZF-mz|KFc|`oll@Q+xQ$AO6m__2DnR`=jstyC46?'
    '|CpYC@K63ozyJ9AKlrWx_T%q-SD*j;cYg2(|9*P-;XnM{AAkFw>BDdT;Sc`cJNocDf2iNz{oYUh?f=n-?|p~q-~TQB{{2sX_<LHz'
    '5C8l(rtcs9i+}v1Z~t?B_+S6%$Ny66`O%+ziifG`pL}0CJhg~!{P<u0@$~(Z-~A(`|KxlB3ORrB{lEOdf7S8+<S%~vNB{TRAN_+b'
    'ezYB{!t~ca`a8ey^S}D>$DjP_?oofqM?d|MJnpZLb;`Y-exx#%-2aI`jkj;6zlYNDw|xFR|D}J(oh8}RIDKdP_TQOLn#0?~+pom0'
    'eAAP}diDQLrjONBKe1=@B6oEs=D+!tdEeXr<Ezx^Pg=cs29FeDOaYnpYkUQfzF%LSKA!gFF8!l#evy;*&`sLo^>X;aPn|EnRySY#'
    '!s1KYLw){RF@;m7>R{jYC-$jB)n`qg{`CK8Y9FTOsgWr?)imYMU(9JWXv(1PwWOtJuGE2Y;B+Q!%i7Uala;h-tVlzCt6x*6wv#05'
    'nYPT@wPn_zDVd*SC9KC&Uba@TNHk@zS~7bPzwK|BTG8B7{Z^yC)%pe>f%U=Opic%h>l4}o6s^XAV{4<dkBwu{o>@y#XGz_sP2-n8'
    'WE#c4wMuUoKq^ul;L|>wo-CK<p1L6bfrHQfmnsIdWFXNz`u~(_fJ<I4ri<+)`(-(c16~0oHYq42K561hO{7hdh?QU-`!&50t)ZZ0'
    'LH~*`k_=FKdl;jL?^fYowck~ulwh(%*cThEwJ50H@(JKDwP5d=yIWLsK3!k=fa#L`^u4e9Y7?Qqr)NuRf3lYc8|w7N*U|KCrR-00'
    'U_koYx}#6JZ>)Y_XJ~DzM=)K<r&d^IdY{l@WqU}osnt?@1Au)O^wUAP$5^I1_r80l5_@4C4P@F^p8(A(+@tn(ugh|(*~VS>Hf0H='
    'nZrhp{%L<~$6EQCd<jnFv|V2iZDJN5GBIa-TL;hf`>empS%@O-?E?@%Iorq5hzxw!Xh+WkwXa65tSQgAV5OgJva+NOMc8j5L?E<4'
    'gxXd;2dX4e<QnH{??1@FXVjUrJa!5Yl=a`=rN9EoSNg2Zvm-TyPMtnFZuZlblMp=;!P*&KW1@s(AqF@D5*&wPp!wvbyC-jI`ZNvY'
    'gl48jPW3cBP2W=*&N%z6`Rapp0{ON3C+-9SMc;_NIoX+Wvca4HM4QMHcaMVZ#7RC?uIQ>yCyBLbwP*feO0`$~rTwZWrX}sO_2q;S'
    'u)IEF#h=7dt%n)8twr>zN6P3eN^?r5woeXhE2Se-_+a^9Tn){&kzhesZ_pF;#SvizoUkxY+z2PhzA$fgWd4vHd9l9>kN@d;YIORW'
    '{=byi2h;PkC#Ua3fDl1g*Dw0sKylHJm9?6>V_Si90V(9WW_qtcm~xeiO(n|~^g)07p`JXIE!!{bF-<Mjhv`XwU4Y8P&$?7BWhxU?'
    'r-6^HOf_Cmr}YGfKq7f`F%W~mxe)zge_d)rw+cJ!JI*%Y!2qJDC`^)n01fVOY>5l{XCH;{#R<7?LYH?>=v2vJYT!@~)`jW09z;L('
    'tpDrZl;@!!UuKyDzqMq>8$n&zWrxzviX?|=U<cc^)`EXe>8J-S5iw15CEqR6JDt=+n+OBS!KV6vl9nFz6sxJA4~No_u`Y{4@tuDN'
    'B&a!TyhP*HFHP(AijUoD_nlRED4-{7S<4-WTn&=NYLoc{tv+PO9jEVOJx+fK&-|@T95EqsoH~9i4^9O0Kt3AIKXU&7%^bBxu@X~F'
    '`q8{c?38-sx=T~p>6fM0lN0fkshVRda}4Bm#HS<)O0V@zNG@5wj#?*b(I;UW))$=3N1!yMXgh`s(H8oZ3?3P6T8)_Wqm3n#_(ET!'
    '$E^3rgX73aJd%n9QFn|wwWoo)=R53^k3VDrci6)Ax3h-ydsl*NXRZgQtftSdL#D`|gR~E#Ur<XTYS<OOmnBlNPM4t`)Plk9fVkp@'
    'has|e1V0g9+0`9yY^Z5R8q!hSuHCr$8ZkyIx#Qgmr&yX=;M+K*c7DIq+I_r%V6*iY%g5@G?8J<h!XEchwViZr(mweB;zgEI(@Xs('
    'alF)DRsYv?rcH#)vLuNMv^_2Bvc}bU>gtrcEUOQGX+vM~tVxA+I#tREpX#vZ>21;amX>E$OQ6fRS7EyJU5%3veTf~3E5?#&S=(F&'
    'IMGfc;4u!r8ZWs_v}a51FZRs(vMjl~AYf$EUkO%51;jWis~IrG*t8t##^~F$J$wkwxt$u^ax3d+Teh+#0lb~MF};^<wVh_q0NS>0'
    '?OW4Q-3p)ePs>#OXq{Ud;MTyrMR^<c)_(g6OpXK%NK-!4B5cQY;PlI$k&@X0TEkRYTUN8yv@K4guys!8mY14s_1%C;W{=|pW6iPC'
    't-pdiTbrD1TpO?ir_>qr{2~-L)q);x0k4w0{;BRZc^|?xk@tnvjx@@zAwEYz4}S30{_g)?{O;ChCBLe^=kxpG=+-alQ=4Lc-dcx}'
    'Q2%=^r}?VWhk@ei`{JCI_q<g_T?VlC;-?2&k=P^g$!)P(58hXd<URQ$Sk~`ryT>|T=sn1ck^(-->1|S)?@4{WC%OzS5$=VCAKs(a'
    '?HKT}`cZR(L_dhHvY5UXKqCGde^X}{oa6;2lq-`Zrnigg6K=Wjr0;BU7g`Td*usFf-~=t=Ojux$_&q%@thK}?w&0a`!K-)D9s!X~'
    '{Y!O0Do)$fIv3h&t1|^9no4%^UCU3sN^KW%x5O@tWfN$-Vw4@L0Q^wl|FvU7G}PMhW&OP`KKx$r0I=Rz?-w&RghDKJ2=;?GGVAGk'
    'E$diIYyDO9|0x}R)7yvQ+!Ca%YwS2&yleJSe!|%Bv^MSH+J>dyYt3T=TibihzqYl!E)5`SThnW_UK0Obi<3W0*Bn#cwXo&VgLG~E'
    '%=Ug=JjFS$YyI<ac;5y6Tl2;`<>0Q#!Zt7>=ja*?)~K(b|MtJr%d9Kk?z)E$qBl2wadw_|-At8jWHYTPf43=MKs%D1-cM;8%W1j9'
    '@=x8`*pAp}8T~cwxQ(HXjZw545*?^fr;c@qJ;|mZ4Ty~I^jqty_J$|iCL|xoY2&b#H?m=GHkPI-O{TCRMQAnfjg_+!!Ez&Ev%%O5'
    'IyM&T5%7eyRfEPv>w>WZJ#RWLsf`aGKt(@-(HUH36L>f6`7|~0G*$3a?a4p#B#r!inmY6(JO`(@3NXIswK<8ewkI6j$fe(Le(3ur'
    'FUhh`;%urXM`Ela`XGVE#7|fk7d<(P+eXn^deYG}!icBOQ=^fI1#m{$=uoOW)pn!RT9T%a<Jm~8r$BvJ6jQ$X)Z`Z^d&A^@^0L7{'
    'F(?57)d@KC-TTR&iPHh8^zx53*&jr)KH9o}v`Kudk1~DAqdrgR{C|4;U`_DN)H%GdcYexf`qcHus&zj4r5|-_S@9d1)l;p!kq?@K'
    'Ot&eWeUQhvOQJ_;Q%@^vfvn|6E0O#LC?S4APc@&8QCcspT?6SOFEPGU9&M>c`!NQ8-#ECbJ4s^^27|4gl#j*Pl!S!!8_<62gk?5H'
    'jH5ncg!1bC`0zorY@I+*YYzHs`X~A~y(zhq89WpxP#P6js}H1-TB|j+dz4GpY~@u!J{6CpXeDVYnoh2w<tVJLmm6XN&{xv8)u~_|'
    'gVyB#Y)o3xa!B+ExS-Z{#%oVH-X*7rZP&&NHUL*&I_Ps;L0BuPVDuhuDoL-3MQc#a#45@9ZM{TK1^?ep=2t#sk6w9d`aymb{bbSf'
    'YqkF+^J1dU*J^L8euD1fgkP<M4$ewed~=OjOPb^A5)ITbfk4x))(b1ctISo<AD&QCJJT~;2+4x&Y-^*o{8y_<fs3(VNnDvze_drx'
    'V+Kbz_WIRpK`$*GW2XSh%3gU@o1TgzZj3v-aH`d3qYs9B$uj}>wOwAOoWLhn;<@W<j?cs0l<m8zs&^CU-%THF_TALbJ9%dpgz26B'
    'iKP({$1RR)f66QG$OL<*AMAV9tM7DOGLPl=_5IG;(wf+Z`p(ZtvgllPK9$GYg4|j!+G~A(XL-`}d&*Ifg3}BmQh;0kY%JCv9c6q_'
    '4|d!;p1T|k@1oWs>aO;Vw@^Uf9a)e}wT1MKkW0v4@cZ>-r4K=`FZTBmjDhJ{reB&~UhKCkSiF!a{xW^+onP;9ORQQhX=y9@BB=KT'
    'lVB+?yf?j|RnfYp5_Xe(L2H`RYI@;5W)4p6OMStg_glZUjhd{)3qHl_=6T0<H6L5I)+$@HvA)Df=x;Da)?H8!0PX!H{|C_XZ?s~2'
    '9B@qbZSbjhdSMT4r|m<ehqbsgiwyC?CrvNinW(vuH#NpGPrqWhO3yLXw5dEfu~x23Z%cKK&UAcqqSQiyqUaOl?u~!z>OcjjNwA>('
    '6RdBvTvPB=;#6<_b;Ts78B6e)8d|k{r3NRcKmX8DkY_3Gm(I%1LG2eCbE=I!&a=N!#;%mr_)R2%N_Rf~?9YAeW=g*_A=k^uiH!+0'
    '6&<bSOhuh>deXmKME|LxQ!%xK>iP6Np2n_(zg_X^%CsFy@-4Ku);x2%cBf0X*0R>OQ+sRcfwp!1+}6ffE!IPcG+D*ltJTpo+J@<~'
    'p0LUq+G_<V!gpy}xFbif##v?P`@tZg>P!RbwP|=TC6=jeRcW!2o-K71dCy)$SMNBhx3y;Dn!YvfP`ziF3S_MYg+QNoN6LnfuDjA|'
    'xH=qe#^$N00ZT~&M)~vdvcKzKw15@zU=&NA_iB0HNd4SC+@=CLF4mhveO3R;dIhN~OTE6C_ra7KQk)>Bff;$689ViC>Ya3DvAV>R'
    '-=xcpeRQ^2ZTZh~_Uomsg}%hv74K#(aApl5wDh&7TmHUf;r{V@#_D7D{g>)ab}A3V+L(T|9^H%>>5^vsxz<L*2`R-6MmPCaOgBcI'
    'eXfliNA~}<%b&Y(t!C-bAKM%28~EJLOkYo)!8!l6^{-~*U4z1p`djVLLRDN6>qiFD?p00QLG&9+YD%+=F>fP#t*k|TBY=oO6Fc0?'
    'oPo=TP0mnvvo|X%voiRuSSH=HlcOE!%3NnXxZ0b+-VFQzYpv`JnWqK?vDW;}t~j~tQeTrHM}5#+HYi9N(fW<vjZm8H4qD&Y(v9d^'
    '*MaGLtj4ls@4y1qG>570&@1m4se|@7dviNOXV&R6)Oye$cMh2PIv?2U>#G^M5_03Lwri}fgqx;ZyEj)m!|=vdmkdl_JG{CPj`dkn'
    'rzh2}))8Pok9NwczV$k0#%7r}J-hly!}OYSXnJ+sdL1oo`d=KU7)3w~r%ycbY^^$H=gd<cs=g_(m5+Y3+jO#Bw~EwNYmFxx*5`_O'
    '2diZ?xO?72SevfH^mfNl?56W@#}iLa;C^h^+1L_Ox)o?2;G5N~XG|48`836zdG6oVdL^zL12)$gY+K&(Etq$3$dOmik2P1HLpKp3'
    'zQ0z{+O>nObUkZY6^h@^v;0<%upg3`CY_{8*Nd0wu&J&hmJy%(C?j2Ob=|Oxrt|!`a>X>ogO$ym&wg-Wxc;<^t@C>B%A8AEiRT(r'
    't1wNjOlu{^+5CJS1g=K;yj5oG%AkiR!?}DD0_X({0+?#{4J%^fc}wy}OPSc^t(J7{dl^0T6+fshkUl%y^m*4Y42CkqK5;s@sZ%+u'
    'r$3R|+L0OL41>zppy0f-X0g)EX-7xIHOSZ7Q2TbS0d3$5+x7hn$@&Hcwl8OU*@cRh&OJO=>=xUx^ObO&&8qlresg}#?A!IGZ`avq'
    'tZz4~r_mcIvzFUAy}s((l{C=!`72K3)p$nIO%2w@C+uK-zJay%4x(A~&8U`spUSIsU}xWKHv~l=>)?E|>#ke}tFYv0N)|X}&%}I+'
    '&u~7Hey>i6C6_QX#f)C&@K?R}T&0)!-~5s=fBF1RZy@u5A035W+`szupS|niUVtz-u=>m)tSV56nOV{B45_}+hPaS&(DF<qJ6K8m'
    'HI!bmprp-;t>MY7GFH_;X5?n(YWlqbs_1gEg)oL=jm5qN*ISo5*fJ>Hgp}v9GU9NMW}3F*cviT41xeGV-#)L%{`cn<EvQ(htlFPn'
    'WJn~v-EObj)XJ@9_20IY-$=iCuD5lz=T+3>7lA}_Yl!m9LDC+C>T343_4BsGJl`{0#)V^GOF0Oy9Pe-ITXp$f_n>b#^X=-*x9usB'
    'Sk;4R2qMVH(jsvc9=dv4O~Rh{H4h|{2lg$;(f2&-$^0{~xBoq`{&_xULo{hLP{^~RI<XyRsP7p&hVPvC?No-XEMS$Sm%2O3Ty-ec'
    '`JwYZrLyvtZC9@D+_m%lDmBf_P!ib*U}LX<jmj#Biq!Ss^=H*-8IS}bK3ehm&|rJp>RY26s%t6z4aa6F{Rn$Is;2t&dVE7|OtgVL'
    'SKQo2>I}VD59EypDF$MFrs&nFqO#S%{jow;k>WO%F6b2Q-BqloI4_#XVv|!*5WgafhIZ7;Kp2o^5&BMGNqN3i4b7D)U5~V{ef4MV'
    'I?{|z2Pl+AhasyzEh8<x@f2^>Vv|qj;&1o$zFN|K`AGlGp6+d<BJYQM417QL%lCm#fCG!f6|BdhLX7-8#|JzQ=eSE|za5|Z|5%q='
    'kG8dX182Yfq;8M1Khk=(devg?v0PyL6`6JN*SF?7qvQ@2t2fTSS-BhH?Y7qT{2VprXlunYM&9Vn>sllfNLO8opPceJ=g+G4Dh%lr'
    '%<|jNpp=RXy>3MaaqR6(=NMT(#{O)}p9gmV{_LSH-Jkz{j%NvqbQLG@>W+^z%ZXUE=@lI^pMxB~B^dW<R>~>L*D!J8Ziy9}MEX4='
    'xy#>1-!3#OFwVNVCFrDAuoORKP{L==DX^fkjDpCs8F;<s|LTvQKkbZYG+Yj-$lLI@ef`X_t=`<nx8=f9K!2V~ucY#9)KK$8(9e;O'
    '#s3Dr=+>!}x5oKaO58GLRBvk+uvAq13qSjd_n_jBzx45!R&h1UcHBM`PtEl?x{B2K^2^Md{n}=nUP}=_ysgeD^*JU8Ti{vdsGuiT'
    'bD*C*BT!f12^+EuG#D3-#ES;V6ubvF8jIAgm$<$D!r%M)ePZYS(tPNduN`%FsIyDBQ)Gc}n+pDcp9Kv!X##2~(8B@aLcfo}a+@ga'
    '@?8B6ysD@N2I4dTuWpE)Xr`^DkF=Ex3w(Q{>*P5mz2#q2*hwZDrm8BxdElrpdDXYtrkbA~X$1;1b)U9HSwQ36SRg)~r`hvKYmLu='
    '^=51TWQMic=CK|EHknTecBkyCnMr6qm<1Ozpmn=Y8}q^1?Q76qQct~+yqQI`bJXk$<iPvy$x1jzTt`1?<te8oRE?*wHDymR=7#@I'
    'wm*OIXTJWcAAkJu2WSPB?A~Ui(@Uj?9I9-Dif|6q6gp<;+)RY=sat=PPI;tPYz&3w+<fYUo^RA22J<<L7ejGW!V*<NjoDgkAoyG#'
    'Q{e%LUY_)S{2ph%qMDy14(`VLl>1o9H(sVjdRrRl0b?{K>DYUqnt8YyrEj^_;Hl%xmy?%IH~ydWcN_e@n%h);9h&i{bWAeI&KPQ@'
    'p>^mqli}rwSD_{i$91biT7KcnO+_ipNOCaF=I(;r-lz@gZoOqyQ!#Hu)rECn(uQ`_OvA}M0dc3fQfPN@i8GUPQwwKTMN@mgRrg2)'
    '9YdbdG$h0zKEUoQRr6azWnuGX1AjieLE)Es>Vc0N^K!#?<~0Z2fa<>U@UypNx$hmmRP(Q+d7^Gt4fEgG{R82a>Gi2cA8Et8S5s9*'
    'hVVKgCVH=DapfH#mUDL=LW$%|9XItXbB;LzWBlClG|s*}-GDrJlnJUx-IBUnSCgJp1b$9V^nP+81W)1B<y6$4$%#4O0R{eH5<IN9'
    'rxpIe=Zbv?8{$MBK<nn+x`~%UuOjpm5?)Qh$B6kCsqg`Ep-%mUsy_5DVkwv69!~6+_&I;EU*`Q|wyu{Spgswo9K-?UTf(LjsR#4k'
    'fnzn(FGq3=LpuxeYY`+8{bdv{pUZ)68&Fq5e)!P<c~ru4M?o7swD0t4LH`xiy-MJJ_?pP{2;p?lQT;Q>vA|=*G1li1v_<%U@bX9Z'
    '_8{&Y5B?qC^`h(S{T>{4f$(<jbAbw&J2w~(PYXN45XiUdC6v-^G<PL1c-fU632GUf+dI<KJ9v*EGs65ZRIeXwG_QR}9}3!P8|1xK'
    'XJK)@EX^IDc^q)NeR@Q2xy~}|{g?4Rv`gKlzbxT@z;S(9`cML|g#Uxm$dT6l5Ad9r#4P`fq~F3y9{;QLeK9L_Q=#1k%>&E(ZK3^o'
    'wOpPTw(QcZ=3A%kJWb=s?#V5ZVY%6`88qH^DrL=eK@P3oMhJE`>e8HU&;ng%$nS1TZLTD>35InuEUC@zdAdF<V6E-8*k+H7O=u*)'
    'J9rYa(}vY_bxUsAXKOm_y6KP!mejerCHDdr*|6!Jp4%YqJQo316VlTbIX5SjoywPs_br81zhUPqPQtH4GU8lrxA0wy+X*)r3fp8|'
    'k!B+AEZzcpN43`&;N6zJM%%-}HC4BRHA`BvlvT^rjai;zalu9w>9kw*8$^LMFl>R%sunpU)BY9pXd7nH+M~_;?O18`2|LTFu_vlm'
    'npLY?wn}ze&uV!EmaNIFRZ)i<*gw%W({fGU_SbLBd#x@X3#|Mytqf`X+bk-}BP<<ls$i>#cV-_6YsL~*maxYx^eRA$Ona-Ags^vn'
    'bs=pU_0Mf8AMM`uID_z=_(iSlDy`vY8Rt6wW&u}e<5y`l=PAjJuB5^)k+>N4eHCSBw@^#)vbql5jaTS^u$ax89UErBCe-e+vAg|P'
    'Se6y!aKwgpv>Pi|SjvUit99ybOE20Z!A`2-QnO3SHPf!C@nL911skqP8?FLNF8iaUn3XH6U-QCdtYp4}?Utq6ELa(<+bphTOW*@6'
    'p<cqo5_V3odor6H{=qWp1-4DZugS`(%~4oVnUzu&mWP!SON6D8wqaL=mxiJ5wf}MZn^IxtV-`DV<71XDmTKQc?O5=ul&0o|u1l$I'
    'Q&Wf;axJ$?<t&%f=EsIpKoWiR@4j)5e3QvI1dFY|zh!D`WooLPJ59mR6AF#aRAFzDOtbb9+O1mpQZHTonqzOjhMMR-cBs8(?ASeL'
    'E4!c4_R!0#u8+TO{S8?mbotPB+<jdLRPcLeeL74vs<!{Z^g;I=8GXmnLIk&0$Xd_UQS-=A95nxpfPS>JeL#+Ni2bRD*x4PM_ha*U'
    'E3KUDdxpNG&Y8%8^zXrI?aZ3?1|>X=P0zo<r|jKRZ+O#o?OAb8y@a%|wtXkG%j6OCf(Rc2^00*)hq8(7=*;Zf*i28bF@c+sm9wtr'
    'n#S%*;m}g3?Rzm;XwOE@E>a!U&BxIAPwurindjfV`w+I7+jllX4Z47%aMt&A-<&czY;8S>*<{%abo%2vTVE;klmU}{b<cF}uiI+1'
    'oCeR*cB5&Si}PA+MUl?g+lYgWReLD+PO*E1wx&z!JJX<OLWWClb4G*ee#ZClHhhgBuj$SDigivAH7~R8Rdr|FO#iLqV0zb%Sq^?N'
    'D4c<~FJfJ0THT$!7Qu`dJD(S>F=qG>oN5Wp^RUc|S#@1u!OW3`H@b)1Hd@(N9}ikM5dSsYc%hwM6N))}Ow1zv+NE#N(sb7^X5p1>'
    'A4(<9gAh2o>(-9LmWaE2W$XI)c{^~X8fOkz=hESyL%*MFRqUIeP|hWGbvBF&yD8sy7vImU^V08?*j;DqOFwpS?$3sW(`=vZnlrLE'
    '5$ItwJgDyMZ{(TcXMwPdgF)aBu(RE5!ka^<we5BTL+Fp3-OstDTbrTzdWn@YhWC!q>UI&23!r2DnXBCkOLW@8((TA5_7TiH$_!!A'
    ';44K_4{)mM&VRelzW41~njY`ayuNY=?opF*vPRZ2-YTdCw%FIce{`AODQzV`7r86X6gM~XVc1JKgk2Ce)`ml9mk?|1V85G~^V~#m'
    '(j3VRwRz`kYX@_7!&->&04aoI``A%f*?W`AHf3L5!^ynS`!C^+YNu=_&e#X;#4Mvv=h{0S@)NBS$IjI2e7(Ecu@FMeKx(H>*E?El'
    'G#l4_^nXuGI<0HS%B=ST_kVWb1F`L#TF5~=<&LM{+dJ)NmS}C=o#EnL8a6yro69Vqh`FRc)s3cr<y0qzX|h769Yq*Sf*+w(h{!De'
    'xrW77bD7jxgw5&295`>^iDdV4%0tei5cg5CrwCg49A^XRNNMow=X{(C>lv@$5Y$QvYeR{a+{W?JpNY~_CAvlw+83MIz4*v-I~&9)'
    'TM2sDSJB>t(<_{QalSaNzs&4UVC@U53Pfn|(|o9)(0nC%Z5RI96B}N_A~4@xW?ar^ImV7+JIA?^<E$2*M7K5VV;7G+m&EB(+YS4m'
    '0|wFvPOoI1F)q^2fjbZLmOR{t<&V>yc&>Mj;5hn5g@>P@r*2M!z1yp_U<w?EuZGAiF5k%E4?p$vQSVSx2GX0OV?fp>oify!bp9ds'
    '!k*OAK1S}CzESuGuI+|7n&N}cc56-S$ySQ4Ti!R$el`f{4%x>Hwpws*C$<13j*&Gq8}GJ?K^3?V7q`evNVd-y=b6u=Q;8;VD*Z`w'
    'j@A#l0&q$R=w{$Nr$xl}@xj_08>_ohxoj5c?*E|^A<t~0oBb5<`PiL)DzO5cAkCgs8f`zC%3Y(2$DjbEgTNt9B<Nn85k|z<b065J'
    'j6omeId<r%`modVJw<Q(2i~0lqZCmi&Y;hNksS~VwIx^6-urBOR1Bl`&VjoCu><)G=ue)_c)rmep1qYb@BLT@7b*(_L%6U0ro2Aq'
    'n;f7LROt`D#CNw|53vgx@8Z(Y=zFgI{cLu8#rbWpsjo}tEzYS_t_<CqlzSe8y)w98Y=o$F4EkC{z}Nv8-8tSTr{dadvS+%Q^aRJO'
    '4qR<*$L)hV5j7At3X8yjakm+}d!^rE60NcK#LS>#rNKp?<Pa<45Ix<;iuBchHv`w$KB%m7f5u^tNuvt(ro(dR=pkSAXE&-T7n{ep'
    '_Z2|nHJ(Wg*UfI1_&;+#X4cL2c5WCl%Gl^3$*<Oo@C3(4y1TsJuAQE7EfJ%LrK{zp#uPma&Q*!Nml^LTs9wLHIlkC+?8$VWzCPV1'
    'nj*wV2OTLu35KAuACA++4xv$)q&F4McD3^84f^Y3?~WaN$*)8sjrkAMR|E-k3_Zj#0__}0()5JAI}kaszc~mQ{k>xhmR%4B<NQhx'
    '?3fFWRBA;sibEosAbT%Wp+shv$!4!o;=+khcN&8|QFm+?D${a2NJsccL)*D8UHk%?c-1|z)<6(~jjE9L%l{$fY@|B^99-JhOAT`0'
    'LoWo$1-C2*>*>J{(?)^>%Mb+kzysyfk-x{T?+(2qUF!G<{Q7=mo>N@nN2~*J4bNSm`8HoYk(fGGnCqDCy8iAs%8RX9zvQHwKrQ3U'
    't-%P55bN!MT08Ej(aSUq5xhAC1W&<!$EYyIw&H9wHe<WaZsJ6Up2$$Z!Eqtm$d8lV^zJnK44lVfu+4MSn7b7}a%Wx$g$vd~u-$gu'
    'VFok(gC7UM9P%AL1XOqZrG+z}LPr@Z_85A}{T@zjZQ1qa*ri@#m9(pXtIMSRI$Y;zz4fa)9oThgZS7=(A=Y~0N=M&!u4V}(o8pAw'
    'g@3z_INI?Su*?pc(w!3@KQ74#a-2ryn7eR4aE1?YnHz{Rb;fryva~%7wwiN?58I_U)|ogd41s_%`*s0evZQ3Fb9Po|obJrIKJ<k6'
    'Ds3W%!Dib76m<-)wu^#&aR{;^Ine~t!c@ha;d`Xb<yiZGp?-?ASvU5+j4~5!gvM4U>YzsUF?8UM9i}>jE%9JG>Oigg!>j!Sw%}+r'
    '9Bd~wuXzVwOESaWzWaljc_QZQF6MIToC+nLhL<>zfE6#)`#*8FjKlyfo?o+-9K*eg_o63p!2a9SQ>XMujk$1s*4XL?l1N~gT3FV?'
    'v)>qm$8IlskC1<87)Vl`MJ}{6znz$=w^As;g)<k;$R7-MoW~=dopE^}sWvi9-=SULIws~=dwlN~C!GVw=_9e#Dg2}!h{bjt@qe7r'
    '5x!FnoolXq<1VMar0;@-fYaZx74UvrvmQOl&PC}V)-f(*jCF)nI`BL>@C+Y$&LYRivE>`bK0PJVUx|;5!<ATTquWNp%WF8sUP*y{'
    '#$eAkh4M~B#+}w!f!Ig87TxcL1)ZE`D@w^UMweeDa=0Mjx!5sh4jp}%8NCaa%oDLg3c4@Fs4XHIqL)dVQQz-JiVKocebUz1WhRVh'
    'WiLEaJl<e)hDY&D&{|`NNe*F^)F6>=S@81<lW;|Oz&M^hrw}US#)6}&uYL?>)|1ijoR%alTs+pN!tN+w9`0rWwhJt@gR*d(ka<Sn'
    'LU|}dP-!Dq;t<S?Llb23D(EY}(bmc6-BZvCL(ut-buYx8m!SKOq`Pxi?hHXqC+sl$KKb6C33z&D>d_gOZiCNWVQ(AUWbD>`!!#$`'
    'F&C_0=>!zS^62Y~rReLwfUX#V8Z$c<wM*$m*B!pO1RdrhnV<03zn6}BZ4qa~6eQ@SG!sb;6(>6aH1^KH{M>Fk-RUkux)*@O{p&)T'
    'ub@pJqMfbz<8(3i`3(wDT*P?nu`bVhK>akMCdW#AYVG@-Dm61JLiZ47hmUw{x7Kh(*W7iwq0Zc)PYxxCkvKWEm`|m@6Q}v^mei;U'
    'vgXK`FUQ;6&oHuM&&)49p1?j!ok(p6!KA~aiA={(4{6E^7w+C95i+)m+!z$n>|7k<-sZFm&gDiC4JO1rk!DVP4~bWfTw$s6#o_Od'
    'wx&)of95}h-XKQ07(B&INGTW4ZGOk@>?K?17dZwN!~7p-{Ev(6mrS0-7$>z0lZF{SKG=R8T)ZQLaDR8kK10VN@KLtCc5I47y`Z`H'
    's17qFr2gC;=l52b-MV5OUxIRLMlg;?d2dG?O#2)q&QTd0#&TPx*=FG>*r79=3jBKvHuA|>i@g{$N6sDl59p1AMTq=LjIDH-Q@YbC'
    'R?iSl8^fzNshCS|=*FI9;`5-O$XhyeZaC4ik+f@$TTjmuIW~?<=chbWaK!I2xxNyt%Q!#Vt=B``Gsi9tB5tokyIsg(CLYS&zQmpD'
    '*xg%WHP0x)papMlh@G;?F#<*7Mtth1q{JCM#HvP(L+9o!H(Dv^RjMC~?v6p48it#C4W-dWJ$>CUY6pk@t)$Mo*sM(Fa5M#$A3~5i'
    'bSGb$aWYcxH1JI~n#Yd5W4K@5L{H5XcxUYCr>@~2X*aile25`9FKtziox087R9W20`cLXqTXM(a0~Q$K+`+m{5r=oKG%ybqcWmtD'
    'R|Z0#XL3J_M3?A^ph@kYJBL%N*~NNEP|ptAsqB&(Kt7;lpc@ZEIxvhXgOd71SGo&1gRR2c$ODH)phyk9+S}kF#6A0jB@zKlnZBJ$'
    '3_(IJ&4S3swX{vUwAAhNz3R#~y%qRez#EKUS-U8_mcnSE;{FVgdn+yQB*{NPK-6u>u?PJvORtNgf3}ia25ePJChrNxxMI{%cc*ra'
    'ar-9++z0FLvdaYz4rgo4b)V17i5UVstTz^S6tl6VW(G7ymW-b2$6WkoSlDGC(k=g%jDU(2!?wh8FC$oN?gG(TdRcaBFZX1$^>gc='
    'sjtt7-b&cToLLQ9c;^kLd)6P!zt5Ph7ySQ>xUFV!mf1q0-=?0-ILDfp=`&Z%V3VVUhM8OaV{J3oibLLa0Fb25vW?B6x-Mzo<}lh?'
    '`&+K6e%#9-W?=p1v($e)1}-%By4Bx&SQeivjz7XHZf84#?TWXXyLr?eFS!cMHjl7ipy5szV6a*T?w5g)bkCjDJ^cJ)+|J51KjZo-'
    '?W(bi)v}DRRm)~+&oIU4p^tFM_JD7uUFhqMA&lR5co3LFd#J?fGfM#eJwtqufV=eTdI$~tA$~213%Hgz7t6pE%Z~l-9*;9&f6J<A'
    'gsfjYmw|bkXMurOro)f@%t>}^5#&e1D42&cQ?};E<{5pY{?fDWi<$zHVJvNp43_%b?_#b=ODVumvo)rHw9O0g(qk_(>N5KMY-1yq'
    'rFV>_8?`zHoQEL>ew8?x?Eh7?I<zya6MZb-a9-H-e9i9EVor0<;<rY9w)o7;!1eaF0RIh~2g8;HAK%rhz)rgIRx^Sp2h5fn*)|9-'
    'bz$jyZrN#JZM(Cg!@SeUA6_r4UjtnrVLrExwM&MBo3MrMLyZHY==V0RXpNoN=!7%(#<{~i&oeuTZ1d1cFT2yB&4cTe0(+*Jww>d#'
    'q0OKXsNC%`*L%8Q>2>eU9oF1-t7L0ET*caLYlrJb(9$^=1BTg)V?-ah&ogV5Wt`hVb2U6ADMIn(ZlyNty$tHePxvg*TMc5j4AvqY'
    'I66k96N)AEFotelu1I|hE%Y?;-jXm#Hx?yXJf8Sgq8>gs3TNx5yq)wu_8Fz<XKXOXP?OS+)H^3moGA#DnQ!MVayn0;*wH96RL26j'
    'F?i%QF2yqJzMg$02D4|ly$E&I6~i2BG$$$2TYSaoRa$zpwDL8!s!ii}Ne%Pn1QgVpIeiX&(j{FMFB`R8UTd}GZijX7mRDx%VFEt{'
    'C7gOjUql*hRJ4yG#VM3Ymo1&Lm~hV!?g<C;U&j3-Jth1s&xLd{&*ZbaCcPO=J7u5An%Z_0!m|1~+OhPcql4f(Ahe&_DZJ(R)B=08'
    'bGA{3ebB$SZ#0^52KANgpd2SK&fP8cT8I0Z%^e)Wocr@tsfTF~1y&L7)${CTK<ZJPx^|2)JNvse+V<p@=gBOBSFDyLZ<Sp@xb8mC'
    'EMAuAb?H?|fG?YPzGDgyLoWmG4?JN#-Kk!66FA)59^%|JPY_M3T*vd=-H`^rYXF8qN-VHa+t17Xj_HnrNdtk-Za3a!bJ3kXk(;YX'
    'oSHh%E%+qZnvxq$iMv5yN5$FHwUx$*+uq=rVJ`5#aa6wK>6>eJ^KP-xJWZUQ>~0X!XuBD^+nIx<-D;MNHj&p@HFYiabXB(=#jz}4'
    '4*c!6YtDYRp14XRH>@e!5@ln@;Qr^11CjF#+AD5`=h>~vY3r>FGsa%P+}*AOMVon3XjG(*#W713hvU$}71UT;eZ#zs?)H{u?w=Y}'
    '8F%o&<Bk2c>|A5&F5pQT*we7A%q&!;tA+dcIaXD3X}z`e=IuL|CVCOD+;+IIqg`Xpm(eEg0n*b_OGeVm+-uz}+#wcFZTHcZFLie>'
    'Q>egRD+9S8LooeAu+Xjdp$y%<<~2KR8R!18W6RxTq~6R8*5>1(o3_r6B$oBs;vr-C!A~PRp{%FpbwNNPbYwBRB-A$y=~fkPLg)ad'
    'F3faV%P-&t=GMGegQiS1^*&~sreft$sxDv_VnLF^jSTWFL|fTdTa|5kKagW%$HT${<I&sYf*@YVn#j(^+Ie-+e>xVAZ_U!yUv+=O'
    ';4kKna^XH-3|5PP@FuqPLN*NTl%gkzuwSqh?WMw8$7}U-Hju6XT&DjCXZoj6_-Xi=x`=Qz^kq{boEgH?(8CP#Oljd}XKLMpvjKi<'
    'g_*9LE*uqlV9-{FKjJXUEV1AWREBlYo_U#UGlR9ZXkiKk!LZ=2W)bknwjMYhJ_9}r2G3GB=s)+@vxrr&ncid8@L6<-#^5U}8?E{A'
    'VM{CPJ?3i>NAp5j`{qqlyhjUqPD!zAu#XloUzSTY?BAlzOU%mJM%2|h%}8x~##)7MmW7ANDGuRvw|h3RSJvEh87t8}6A|LR7rC0s'
    '+UAivoc&#JC#s*9Me+Q6vQp+!$RJz^i8U{ci&@|Of1P13t$9|QqfEC>_+&ykiNo7hQR4n>q4~6TnA!K%4~_zVhUwO5R~=S4e9D4r'
    'qQw>P<9y}Nl@|1E!(OiWt9E1J{to<SJ%~BQIz(BH+n~xYl@=Zfeee~RY#+i0)Q0=VU>EqM-@6Ojk?(zH5JP8ay|Zu3pES=_YvLKJ'
    '!B&dz!3DhlW0n)=EfH_8f%gq3FR)U%g0Sb-3{A+LZS$8L>le%h{9<{V8^_ht3f!<vtj_9t*pI@6%`x{=!Ol*Okz^60TX+bk0*nG|'
    'u%;_r#{mnek#lXU5hsr2E(^|@;l|#3H@(NNfg9{Xv7m!9uC-XX#5f)E9uCqLVPT-_el>IZ05@q1V)Iq($ZB|&JF~V}@(V(e>x9_Q'
    '9IaW9V{H+zL;lL$>XP(Dka#+3KSNiJLkWx3j9dfetQcL8a(+@|w!WD~4Oz=AOVNKVVh1gnLpbZb_oA~1a2zD-(DLW`L^$<=L+l~!'
    '!NrZaIK8?R+gSx`af4I2#X|wLW2=2F#9`I<rJvkunfaEt6yLW7*8;p$v7$<fbDpOd_t1)aa?O4iwrJ-x*3>kjz}3<)Eb&bV%p^ET'
    'Kw&L_Ux6=(2^P{Y*rJ;Y?EOu{1~t|8&v6L$R3)ZdaMyTzt_`sy@VfO>fK6&#5pAEx)nMV&U0@EZk2PootWTN2nk&`aFBp}@^#E+*'
    'J88|c*zu<AK%4Uod+O0KvU@>y94>2K4A=B5Za(=+rt`w~S%){l6<1>Jc2Mdd4NL^A;^$k6Gv8<tA?1qFvS>KOC`+TBNdvCCAkTiT'
    '*El8P%#Ia{UpXj~BpcG1l~n&C&H(N=>;Ia22{AW(Wv4j#)|?xbrvF4Zaa>5M>uz8B=|U%w1v@<EtJI+O{BDBuG!sg!h&QnMfFI+m'
    'cM1;vFhMbh2i{G#(;SmJ#o_Q=1T=X+kr~UkcHfp(NgKbuvgrlw8^83mH~hqZ{sj#|t%?P<GOojFra-bX8H&jSXG+(~&GdK+DMCvi'
    'XL2uY@?1N<aLHX56hw4z-;L<>eaapsM^IRynY$ZJs?T+J{WkMS#%dYq=6(!4+7vc^V`zqty}phyI{U!RV~atC;FD#PJkyYKJ@)4D'
    'wAaEKL%m@Y)&sbEqE~Z3JlqQi4+NHH24JaE!@)elH#H4z#8qlNQhJ)HvbzGG8?ivCGD!;0*C+P`Z(RD7dq;%C+LfxURaZ?NY8%{_'
    '?;l)h;g&^cn(wX*JgD{%ksljt5D~j9aCv7T!{}k=cG|G{OgI+N%gpz?iwXt?vK2StMyOYja83hL-eG25-a^-hYm*|a2Pj)4tR7Pb'
    'p1W8p=J})K<~fYvGWMP4H(33i)q4i4e@mwC2KNx)448ds-tC%Sjqp}SkMrRjz65a;{>pmW{8d;Tr_TDhdG5*K104fi+%sThJLhta'
    'g?^UiPAAQTS<4&o*0QlgJG+lF_vu-hGK*8ComTbS1yH$hbEm?F(h1n;%KRLR!ZfvRqDpD(R%7E8Q%2~+Zd5qi2T1NTvQ}l<qbp8Z'
    'fED_nm)?XnOpxS6bDdQvL-)#f$Ib*7{_Op#s;ZqBnmItHKEx>)WydZ+O1L{G4}WIRE62F@0;kX|I-RX!6yaaL+Z6deH9&VPklcc#'
    '9Kr(RLMuvGs9fAix-?4}v(YUVSh$on&j(t+<jxU8rwxm8atTXnI;*eYO2YM(p+g&M_#$TQ6W;uBOkS$@>0%Z=`qu!lyl-V3Xy$6h'
    'pT!MXb$C=5ExY0#@*B^8H#3yYX0EogjdBP;5Lo44QMXq#2;CK!nZgv+Yu-7KISDWYHgEo{$qYBe4_5x}Ro?0G|4`kJT#q?c_xd6@'
    '8a{uVmf0gc_)kwf(I2T-e54hZrO2Z#bGS&>W%+1!Tbe^1B_C-^_h@x$S#zIUj=q#7m$2xvdhm@_94S6__RQE;D~~8p>7dzqhwm8n'
    'Cm-K;fO1Z4{x6a{4|hp+^z)z1Y-Lw2wq7nguYJW_ME$MWB7_pKdj2;fGq_CHRX6vyUoE&wv2u(D&|DYnkSAo@ZhU+ReC3hdHHEPT'
    '#7(f30%<_Fn^siixF)p8rfvmnET*8AsHC<G5tFH8l~AoKb1`yLN@{TiI@KeYtMWhz4kEavxqU(DrHNJ;@Cd@8-pWR-cTK%3l=gB6'
    '*_J$a8b}`Qqxm%k!P4|!JX+dTdikVN=q6dT5VF}K7i_5&^uCJ<w57IiA2cCT!@)IWw@m^c64cd9FD_HBQvtrEgs;hox1BUDQ@hzU'
    'K&d69F%>#M+(lt}XJ6DQb+dFb=hEsxTHiM})tWjN^uFLDX^u2KXUz;R7XeOy_rs#(h4tnxu2@&M(JSw%T>DbAr58B9Cb;zJ){$BR'
    '!B_6w9=PNhldB@?fx1;EGY||F&r^*xkb-e$i~;+r=IFip^%|@?6JOa|vYf!Qbf$I1)!%@+0K>&thO@NN7{rxt7VyG8waI7>J)Q8$'
    ';$Ez<QLYyF<Rv)6F0(2TccFrByb<IE*C(PS*d2ajp$Y6AYM9Dw#N~b&5g9BtHTYP@Z&ALBN)bc@9jq;20^%{ODJ!$L1so$t!PXk='
    'pdzPBB)Y@!;m%W`#_>}tV=Gun?O5`dosG>YSXPLZ=;4z$5I%v;AvHu$8(W&Sf?eymQrS=^2;xlC?g$or0K+eli94lD0H^?|Gs_A@'
    'DK1t^r8^BC?mP{WJb{13|8aqNvIq~kK21=5s?K>wga^iYAouWzXzq!)<H`6sh!%ls^%L{0tj^Rq-_GPm2Y=7n#hgD`uJzQW{^jz7'
    '7Ldbw&|;kTbAA`be<a$`SPqZV{&_^q2#XP6F&+wHKP>pHaU+t)k|-clQg!j@LP-<TD+77r5h%3&g%L`RL}wO#!b)jmiboUiJep`g'
    '^CV%LcCpjE3yV$B&+2`g0>p{1h0JeTeztTh(uDDc?a!BUWuO6SC0LM=+)2wf@sy|+kWD5TQo(}F<El;E0J=XlY)S0?YO>0W<c`46'
    '_S+D@axV#cwcT*-goot@`D@II{&K3Ht27}dVpYry_&nHwg)0cA%5_S;T3CW>)M~jk7((!L5E(;bW@J92{$c?WP)qAu(O?Ht>8ma1'
    'GC!^!?!w#eG%AJ0yP%ZWB2*xTg{Bh5@0`3W8p#5YGY~z4@iQz1yVc`kWYj9j>RDBfw(-u|bMERptKDK^cvKDi*`!ztwo=ePi?<=#'
    '<2KCu?)4hgLL*s7M9L6Lq5h-BzR+kH8Vds^<A|S;5n+Q@4kulZSAVT4qG=e}F?}a3WkinRW~<Rma9>IzZeBpDFnZWvY0k8=9>{zi'
    '^SxJ-XA8({i=tx^t++6-<I3FAM{(*2(KXz|RK(KYQU;s(wJ}2r%HXYNWDnF@Y@3vVv<M>1cp%9)h{gSgh|)IfU;de|-81AZkB2ow'
    '2|+pKNl5n^wX2uGrwKVI9ZdTy3>(%!RngRD?#Fqi7i>pRkq|jPy#m4Do<?P0IB_FU1zP{1s>DOdl{*qSz1zy8u+WA^RvmB0;yLm6'
    'Q|AkLOV6eQ!>bIIx9M;W4AQv?-^q#eyjsKMl3kEvhwR#|$D~=}ZQbfD?u*o4zIA(HLCAVCdkYnu;tFUX*yjf{2L*%51EZRR3VfQl'
    'b`3Tz1Z)<lE4vWS4ur(ue;bFchK7RHX4#rJY-8U~X2kAHMnL)rfu_jpd?G*3`*gGvI;gS|91+zAatmTkA{VrnvLUuMq9ZKUOopQ~'
    '*t;IXYTNS370Xh%J=q3iy%#?FN5;+0a5-R*Yq@o0KZWD0ZSen|LRZ*V&*sKe%FHG~QWrwmiL9g9QjiNN2#MXah!tWRu9{@x1Xmi|'
    '0`_&)+#K|Na=CNTn^rYPV=tK-4DlUf;lhYGj<_b+tPLdSj=}p(9sljfo<_8ELidR`?;LPCngf#~ayE_WvI*5kt!ZsJau?`c1rOV%'
    'bmVS1<TXyY{j9p2K%|MxhhO>X-@XS0x&Uf4)4C!2i?~zo-t1tc7fu&KJ~!bNU2QkH8r|&EE$VZ4Gu$`dAgZw55kiCc&dK6ZKlmMO'
    '@Aoi9kQ~u#)#W>b>6!!8R{lgUXZ>#&-(>N?^?RaO7sw5bGvHE1@&1{-3aB-_tc=xzIEN=I;pUbT%lCrVRoC9w+Uw+%_}vz{`~7P0'
    '==<0A|F-_r)t8$$7s+o~_Y0QGS8wFgr)%AO;ivYGr_<wQJnX-8*w<hC!prGU55u*if&V6-*5KW70TIqceIaG|L?XdEN($ejnLgv('
    'YoPtF@?w)R!|zQlEd;9Nfdsl_asQa9j4u7P`YpVZcyI+sv;FEDa^)7FNvur|7E$nLvBfK+p4XATC~;;e%+a4Z@I2ffo(|DWGb6qe'
    'A4n%at$o}NL<=9Nb~BL1#IQ8VI4qrL@7yj*u*Sm1b)N%;vTh1>bGL-Uolk+=p5zhD-DX5!!NLB!PJC$qxIYHD@oc5g<$B2;Ro0EF'
    'T+S%r?7Ki2!h<+S^=PSLfG~{(Y84>hjR?biS!+V$G_ly{A$9J;MNM^zhf#*4T7L=JDBfy|I4Z=7ZTNRbFUL?3w;3@k7_kSjD<nya'
    'In`X6sfX&M(aJ17xy4biRfH5o)Ih`w(0V4ZE*|?l7nexm<U#Z>#=I#gySLb8eFPLB>f9~zyJIk(X*k-4ZRkRzbivKcXsxtme`erE'
    'Eq5+3D{Id9%{jlc&?{$Y5z<`;7`2^C7y;8LE;H=TxkPB4(wvU;bD2J5FN0=2$*H*Y=E-+&X+hhY(lX<iYut41A$>XlJyG}L6k&mL'
    'xv@JAB$ip{sf6_{nQO@-uA?T6vabKTh6<x_CQHlS1M0V&ZjPA`h_8O3>Cpwmjm1+}3G&63H)XTs;sI_9`WK6qo~*3LPPgBT(ypnv'
    'VZwv4<tnHb=F=Akb+NR9nC=>}-PJ4Tq0ruIS!)y0V&WjSTHCPikJ)ZW<`Ay9OhU}q>=t2N4jz@A6t=}$xBoM~8Rh*DG2;#{11?QV'
    '#A!w?dkFD(rrYuZu>d&xjPve}AjKU^f@Oy&1ep#dZ?X95Lk522mGtPepI#t}A81FF#L|bbD=rwRUyj@;$8yA_gI!0I_@lkiU#{{1'
    'ziS~G=EA2!g<S=XJe(}@d~rW`sQ>8k<zo|?S9!*$H-BpN*yjHJxbfgExYPC>qi(?>+Ty#Lgnt)-s-Z&=Zp{j#zpImLF8iH_6EC}v'
    '^&;v!oqR)<YqQN~>%-36WLw;LI@*s&^yWg_<iF^ZJD)DBsX)FBYGl_`CI#sYEO*m?OIxm#0EZiiMDe8uk5scfrb@R@EwyteAj~T?'
    'rE3PaFad@kXt-}NSu{0+mW=rAI35w}ful^STynT*3IlXEg02n0cIfc_c=axeH7-ohdCl8YYVi``zsEv0ZzZgtWh<|Ia*>qXmSzL4'
    'AkyEkezs`#?u)1MuwX4~KC@vbk!9_H9M*T>ecW6#KDnE!^DAwR80#Kz)eojl`%5~{rhXv~aL{nMkm_?SG70nf5(L!rdEd&nz;~r7'
    'Xr}TW8jDzC4b^>eH^sK_Xw+0Q&!sb!Qg!J<b$l~%bcJe@`qDse0i|j;>);R;HHeQeEXj}x!>GzY1hYxMC%|wIC=80)3sa&uW$QvU'
    'cg^3x*UjeL^xN8q8fC|2=+84IGwq!WmTPC=xt=}kD%Lf3p-|TLw6?v5+LGH@N^;38EMI($Xbwny(R!?%wGGKxi0lDvLQMW=@7n1A'
    'yN>R7d-zb?Zf1=%LR0avEvgO7*C=~6p|$3-Jv`;HSulf0E5QzFSsXtQTysz~__LIaa!ZTWWis8uJm3u50!9kTZvu$=WaVtuO`LAu'
    '-m2#Afp9k_e=>MKF<|hMN>!DaCScHErk;Fna_>HYJu6`0<?=*vN^btl1=3mU@+p^<)Ve7zE~&OX-sBNaai@DSus_w*G18tw^YlsO'
    '%f+wIPY57u`7K?aY)nzEw3|Q!(%qQ;k@415R{Ll&Sx9xmQLV~qn`>er=0{#1o^6@Ou({WFCLxx`VE#O^mB$*t<PmClr1__((he<^'
    'MZ4!YOwVI$9rc*x*}f%FBJD^v>nIxLc)0r<s02rXf{HJHy>3(OB%6Xvrev8CmCzTiCA{C;{6cEn1y_<9r$8m=z!WCXvi@&5C~Zc0'
    'U@uV-7kXCxl$f4SLmaauu}?R*!iTTiPa5l=Np<Cl`xcL@t8Ij<sLU7gUz7e8lM=_Fi5jj2mnN&hj<74a%__;hQbK$!QyaxuWgua$'
    'q#>`)^emJvYs*?MZ>BEo);C#ek*j??6-V=xa%pYt=C<%~_j&S8TsEwKNgyv)i83U_nNs3xQfZS&TYjCjci|uqGU3cpE{UcT+Xiit'
    'YAcUbhj;HtMZB{VeQWjDx3+>Bll~d#-`N_q^oV}(j>y&|;%q;$2PO%h%Dijj^26Oc1eZ=@XPSJOY)?w1O;T-AYm-H53C;6T;yPoJ'
    '=NDdtO<HXdXkB?Pzz0?<72zz+W#Gx`gPhys;MShY&nXqJ=z}TD(d@&^Vp`g;@8%a2BE+H!5it~1eJCa01XwJ#0+7$7$dEOQJqLnR'
    'nRFpQ3f@CTZK@unlo>Cv*i#{9NWp|n_73z;A(x`yjn+U$jLF?gL`H!G+|H(tzWL2>{(t^eJ~0'
)
_B62 = '0123456789abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ'


# ----------------------------------------------------------------------------- low level
def is_mesg(data):
    return data[:4] == b'MESG'


def read_mesg(path):
    d = open(path, 'rb').read()
    if not is_mesg(d):
        raise ValueError('%s is not a MESG file' % path)
    cnt = struct.unpack_from('<I', d, 0x14)[0]
    cat = struct.unpack_from('<H', d, 0x12)[0]
    ents = [struct.unpack_from('<II', d, HEADER_LEN + 8 * i) for i in range(cnt)]
    offs = [o for _, o in ents] + [len(d)]
    raws = []
    for k in range(cnt):
        b = d[offs[k]:offs[k + 1]]
        if not b.endswith(b'\0'):
            raise ValueError('%s: string %d not NUL-terminated' % (path, k))
        raws.append(b[:-1])
    return {'header': d[:HEADER_LEN], 'category': cat, 'ids': [i for i, _ in ents], 'raws': raws}


def write_mesg(header, ids, raws):
    tab_end = HEADER_LEN + 8 * len(ids)
    out = bytearray(header)
    body = bytearray()
    for i, r in zip(ids, raws):
        out += struct.pack('<II', i, tab_end + len(body))
        body += r + b'\0'
    out += body
    struct.pack_into('<I', out, 4, len(out))
    return bytes(out)


def decode(raw):
    """bytes -> editable text. Control codes and any non-text byte become {{..}} tokens."""
    out, p, buf = [], 0, bytearray()

    def flush():
        nonlocal buf
        if not buf:
            return
        try:
            out.append(buf.decode('utf-8'))
        except UnicodeDecodeError:
            for b in buf:
                out.append('{{RAW:%02X}}' % b)
        buf = bytearray()

    while p < len(raw):
        b = raw[p]
        if b == 0xFF and p + 1 < len(raw) and raw[p + 1] in CTRL_LEN:
            flush()
            code = raw[p + 1]
            n = CTRL_LEN[code]
            payload = raw[p + 2:p + 2 + n]
            out.append('{{%02X%s}}' % (code, (':' + payload.hex().upper()) if n else ''))
            p += 2 + n
        elif b < 0x20 and b not in (0x0A, 0x09):
            flush()
            out.append('{{RAW:%02X}}' % b)
            p += 1
        elif b == 0xFF:
            flush()
            out.append('{{RAW:FF}}')
            p += 1
        else:
            buf.append(b)
            p += 1
    flush()
    return ''.join(out)


def encode(text):
    """editable text -> bytes (inverse of decode)."""
    text = text.replace('\r\n', '\n').replace('\r', '\n')
    out, pos = bytearray(), 0
    for m in TOKEN_RE.finditer(text):
        out += text[pos:m.start()].encode('utf-8')
        tok = m.group()[2:-2]
        if tok.startswith('RAW:'):
            out.append(int(tok[4:], 16))
        else:
            code, _, payload = tok.partition(':')
            c = int(code, 16)
            pl = bytes.fromhex(payload) if payload else b''
            if len(pl) != CTRL_LEN.get(c, -1):
                raise ValueError('bad control token {{%s}}' % tok)
            out += bytes([0xFF, c]) + pl
        pos = m.end()
    out += text[pos:].encode('utf-8')
    return bytes(out)


# ----------------------------------------------------------------------------- validation
def locked(text, ignore=()):
    """Counter of the tokens a translation must keep. Tokens listed in `ignore` are not counted at all (any number of
    them, including none, is accepted)."""
    c = collections.Counter(LOCK_RE.findall(text))
    for t in ignore:
        c.pop(t, None)
    return c


def balanced(text):
    """True if start/end control tokens nest properly (ignores payloads)."""
    stack = []
    for m in re.finditer(r'\{\{([0-9A-F]{2})(?::[0-9A-F]+)?\}\}', text):
        c = m.group(1)
        if c in START_END:
            stack.append(START_END[c])
        elif c in START_END.values():
            if not stack or stack.pop() != c:
                return False
    return not stack


def check_translation(src, dst, ignore=()):
    """Return list of problem strings (empty = fine)."""
    problems = []
    a, b = locked(src, ignore), locked(dst, ignore)
    if a != b:
        miss = list((a - b).elements())
        extra = list((b - a).elements())
        if miss:
            problems.append('missing: ' + ' '.join(miss))
        if extra:
            problems.append('unexpected: ' + ' '.join(extra))
    if balanced(src) and not balanced(dst):
        problems.append('start/end control tokens no longer nest properly')
    if re.search(r'\{\{(?![0-9A-F]{2}(?::[0-9A-F]+)?\}\}|RAW:[0-9A-F]{2}\}\})', dst):
        problems.append('malformed {{...}} token')
    return problems


# ----------------------------------------------------------------------------- kinds / JSON assets
def kind_of(fname, text):
    if fname.startswith('ODR') and re.fullmatch(r'else|\w+\(\d+\)', text):
        return 'command'      # script condition, not translatable
    if re.fullmatch(r'(\{\{[^{}]*\}\})+', text):
        return 'codes-only'
    return 'text'


def is_json_asset(data):
    return data.lstrip(b'\xef\xbb\xbf')[:1] == b'['


def read_json_asset(path):
    return json.loads(open(path, 'rb').read().decode('utf-8-sig'))


def write_json_asset(items, path):
    """Mimic the original layout: BOM, CRLF, tabs, \\u000a for newlines."""
    parts = []
    for it in items:
        msg = json.dumps(it['Message'].replace('\n', '\ue000'), ensure_ascii=False).replace('\ue000', '\\u000a')
        key = json.dumps(it['MsgIdName'], ensure_ascii=False)
        parts.append('\t{\r\n\t\t"Message":%s,\r\n\t\t"MsgIdName":%s\r\n\t}' % (msg, key))
    text = '\ufeff[\r\n' + ',\r\n'.join(parts) + '\r\n]\r\n'
    open(path, 'wb').write(text.encode('utf-8'))


# ----------------------------------------------------------------------------- progress
def _fmt_time(sec):
    sec = int(sec + 0.5)
    return '%d:%02d' % (sec // 60, sec % 60) if sec >= 60 else '%ds' % sec


class Progress:
    """Prints '[ 37/137]  27% |#######---------| name  detail  ETA 3s' for every step.
    Redraws one line on a terminal, prints one line per step when output is piped/logged."""

    def __init__(self, title, total, mode='auto', width=24, name_width=24):
        self.title, self.total, self.n, self.width, self.name_width = title, total, 0, width, name_width
        self.t0 = time.time()
        self.mode = mode if mode != 'auto' else ('bar' if sys.stdout.isatty() else 'lines')
        self.prev = 0
        if self.mode != 'off':
            print('%s: %d item%s' % (title, total, '' if total == 1 else 's'))
            sys.stdout.flush()

    def step(self, name, detail=''):
        self.n += 1
        if self.mode == 'off':
            return
        pct = self.n * 100 // max(1, self.total)
        fill = self.n * self.width // max(1, self.total)
        el = time.time() - self.t0
        eta = el / self.n * (self.total - self.n)
        line = '[%*d/%d] %3d%% |%s%s| %-*s %s%s' % (
            len(str(self.total)), self.n, self.total, pct, '#' * fill, '-' * (self.width - fill),
            self.name_width, name[:self.name_width], detail, ('  ETA ' + _fmt_time(eta)) if self.n < self.total and el > 1 else '')
        if self.mode == 'bar':
            sys.stdout.write('\r' + line.ljust(self.prev))
            self.prev = len(line)
        else:
            sys.stdout.write(line + '\n')
        sys.stdout.flush()

    def finish(self, summary=''):
        if self.mode == 'bar':
            sys.stdout.write('\n')
        print('%s: done in %s%s' % (self.title, _fmt_time(time.time() - self.t0),
                                    (' - ' + summary) if summary else ''))
        sys.stdout.flush()


# ----------------------------------------------------------------------------- speakers
def load_speakers(path):
    """speaker table (.xlsx with columns file, id, speaker, confidence) -> {file: {id: (speaker, confidence)}}"""
    m = collections.defaultdict(dict)
    if not path:
        return m
    _, rows = read_xlsx(path, ('file', 'id', 'speaker', 'confidence'))
    for r in rows:
        m[r['file']][r['id']] = (r['speaker'], r['confidence'])
    return m


def builtin_speakers():
    """-> {file: {'method': str, 'labels': [(speaker, confidence), ...]}} (labels follow the file's string order)"""
    if not _SPEAKER_BLOB:
        return {}
    d = json.loads(zlib.decompress(base64.b85decode(_SPEAKER_BLOB)).decode('utf-8'))
    out = {}
    for f, v in d['files'].items():
        c = v['c']
        conf = {'h': 'high', 'm': 'medium', 'l': 'low', '-': ''}
        labels = [(d['names'][_B62.index(c[k])], conf[c[k + 1]]) for k in range(0, len(c), 2)]
        out[f] = {'method': v['m'], 'labels': labels}
    return out


# ----------------------------------------------------------------------------- commands
def list_assets(src):
    return sorted(f for f in os.listdir(src) if os.path.isfile(os.path.join(src, f))
                  and not f.lower().endswith(('.xlsx', '.tmp')) and not f.startswith('~$') and f != MAPPING_FILE)


def read_table(path):
    """translation workbook -> list of row dicts (keys: id, kind, speaker, ..., japanese, translation, notes)"""
    return read_xlsx(path, ('id', 'translation'))[1]


def write_table(path, name, rows):
    write_xlsx(path, TABLE_COLS, rows, sheet=name, widths=COL_WIDTH, styles=COL_STYLE,
               auto_height=('japanese', 'translation'))


def cmd_extract(a):
    os.makedirs(a.table_dir, exist_ok=True)
    ext = load_speakers(a.speakers) if a.speakers else None
    built = None if (a.no_speakers or a.speakers) else builtin_speakers()
    src_label = ('custom file ' + a.speakers) if ext is not None else \
                ('off' if a.no_speakers else 'built-in map (%d files)' % len(built))
    files = list_assets(a.src_dir)
    print('mesg_tool extract: %s -> %s (one .xlsx per file) | speaker labels: %s' % (a.src_dir, a.table_dir, src_label))
    pr = Progress('Extracting', len(files), a.progress, name_width=min(40, max([len(f) for f in files] + [24])))
    n_files = n_rows = n_lab = n_labfiles = 0
    for f in files:
        path = os.path.join(a.src_dir, f)
        data = open(path, 'rb').read()
        rows = []
        lab = 0
        if is_mesg(data):
            m = read_mesg(path)
            labels = None
            if built and f in built:
                if len(built[f]['labels']) == len(m['ids']):
                    labels = built[f]['labels']
                else:
                    print('\n  note: %s has %d strings but the built-in map expects %d - no speaker labels'
                          % (f, len(m['ids']), len(built[f]['labels'])))
            for k, (i, raw) in enumerate(zip(m['ids'], m['raws'])):
                t = decode(raw)
                if labels is not None:
                    sp, cf = labels[k]
                elif ext is not None:
                    sp, cf = ext.get(f, {}).get(str(i), ('', ''))
                else:
                    sp, cf = '', ''
                lab += bool(sp)
                rows.append({'id': i, 'kind': kind_of(f, t), 'speaker': sp, 'speaker_confidence': cf,
                             'japanese': t, 'translation': '', 'notes': ''})
        elif is_json_asset(data):
            for it in read_json_asset(path):
                rows.append({'id': it['MsgIdName'], 'kind': 'text', 'speaker': '', 'speaker_confidence': '',
                             'japanese': it['Message'], 'translation': '', 'notes': ''})
        else:
            pr.step(f, 'skipped (unknown format)')
            continue
        out = os.path.join(a.table_dir, f + '.xlsx')
        kept = 0
        if os.path.exists(out) and not a.fresh:       # never destroy existing translation work
            try:
                old = {str(r['id']): r for r in read_table(out)}
            except (ValueError, KeyError, zipfile.BadZipFile, OSError) as ex:
                pr.step(f, 'LEFT UNTOUCHED: existing %s.xlsx cannot be read (%s)' % (f, ex))
                continue
            for r in rows:
                o = old.get(str(r['id']))
                if o and (o.get('translation') or o.get('notes')):
                    r['translation'], r['notes'] = o.get('translation', ''), o.get('notes', '')
                    kept += 1
        try:
            write_table(out, f, rows)
        except OSError as ex:
            pr.step(f, 'NOT WRITTEN: %s (is it open in another program?)' % ex)
            continue
        n_files += 1
        n_rows += len(rows)
        n_lab += lab
        n_labfiles += bool(lab)
        pr.step(f, '%d rows%s%s' % (len(rows), (', %d speakers' % lab) if lab else '',
                                    (', %d translations kept' % kept) if kept else ''))
    pr.finish('%d files, %d rows, speaker labels on %d rows in %d files' % (n_files, n_rows, n_lab, n_labfiles))


def cmd_repack(a):
    os.makedirs(a.out_dir, exist_ok=True)
    files = list_assets(a.src_dir)
    ignore = list(a.ignore_token or []) + (['$[僕]'] if a.no_pronoun_system else [])
    ignore = list(dict.fromkeys(ignore))
    print('mesg_tool repack: %s + %s (one .xlsx per file) -> %s' % (a.src_dir, a.table_dir, a.out_dir))
    if ignore:
        print('tokens not required in translations (any number, also none, is accepted): %s' % '  '.join(ignore))
    ignored_only = found = orphans = blanks = jp_mismatch = 0
    inherited_total = parent_diff_total = 0
    parents = {}

    def load_parent(fname):
        """For a copy file 'Name@where': the main file Name's decoded Japanese and its translation table (or None)."""
        pname = fname.split('@')[0]
        if pname not in parents:
            res = None
            pp, tp = os.path.join(a.src_dir, pname), os.path.join(a.table_dir, pname + '.xlsx')
            if os.path.isfile(pp) and is_mesg(open(pp, 'rb').read(4)) and os.path.exists(tp):
                try:
                    pm = read_mesg(pp)
                    res = {'name': pname, 'texts': {str(i): decode(r) for i, r in zip(pm['ids'], pm['raws'])},
                           'rows': {str(r['id']): r for r in read_table(tp)}}
                except (ValueError, KeyError, zipfile.BadZipFile, OSError):
                    res = None
            parents[pname] = res
        return parents[pname]
    max_lines = a.max_lines
    extra_exempt = set(a.line_exempt or [])
    checked_cells = too_long = 0
    long_files = set()
    no_table = []
    pr = Progress('Repacking', len(files), a.progress, name_width=min(40, max([len(f) for f in files] + [24])))
    report = []
    applied = skipped = touched = 0
    for f in files:
        path = os.path.join(a.src_dir, f)
        data = open(path, 'rb').read()
        cpath = os.path.join(a.table_dir, f + '.xlsx')
        rows = {}
        if os.path.exists(cpath):
            try:
                raw_rows = read_table(cpath)
                for id_, n_ in collections.Counter(str(r['id']) for r in raw_rows).items():
                    if n_ > 1:
                        report.append((f, id_, 'WARN', 'id appears %d times in the table; only the LAST of those rows is used '
                                                       '(a sort/paste may have duplicated rows)' % n_))
                rows = {str(r['id']): r for r in raw_rows}
            except (ValueError, KeyError, zipfile.BadZipFile, OSError) as ex:
                report.append((f, '', 'ERROR', 'table %s.xlsx cannot be read (%s) - kept Japanese' % (f, ex)))
        else:
            no_table.append(f)
        f_ok = f_bad = 0
        game_ids = set()
        parent, inh_tried, inh_ok_f, parent_diff = None, 0, 0, 0

        def tr_of(key):
            r = rows.get(str(key))
            t = (r or {}).get('translation', '').replace('\r\n', '\n').replace('\r', '\n')
            return t if t.strip() else None, r

        if is_mesg(data):
            m = read_mesg(path)
            game_ids = {str(i) for i in m['ids']}
            new = []
            if '@' in f and not a.no_inherit_copies:
                parent = load_parent(f)
            for i, raw in zip(m['ids'], m['raws']):
                t, r = tr_of(i)
                inherited = False
                if t is None and parent is not None:            # a copy of another file: reuse the main file's translation
                    pr_ = parent['rows'].get(str(i))
                    pt = ((pr_ or {}).get('translation') or '').replace('\r\n', '\n').replace('\r', '\n')
                    if pt.strip():
                        if parent['texts'].get(str(i)) == decode(raw):      # only when the Japanese is identical
                            t, inherited = pt, True
                            inh_tried += 1
                        else:
                            parent_diff += 1
                if t is None:
                    new.append(raw)
                    continue
                src = decode(raw)
                if r is not None and (r.get('japanese') or '').replace('\r\n', '\n').replace('\r', '\n') != src:
                    jp_mismatch += 1
                    if a.require_japanese_match:
                        report.append((f, i, 'ERROR', 'the Japanese in the table differs from the game file for this id (sheet sorted '
                                                      'by some columns only, or the Japanese cell edited?) - kept Japanese'))
                        new.append(raw); f_bad += 1
                        continue
                    report.append((f, i, 'WARN', 'the Japanese in the table differs from the game file for this id (was the sheet '
                                                 'sorted by some columns only, or the Japanese cell edited?) - translation still applied'))
                if kind_of(f, src) == 'command':
                    report.append((f, i, 'ERROR', 'script command row - translation ignored'))
                    new.append(raw); f_bad += 1
                    continue
                probs = check_translation(src, t, ignore)
                if probs and not a.allow_mismatch:
                    report.append((f, i, 'ERROR', '; '.join(probs) + ' - kept Japanese'))
                    new.append(raw); f_bad += 1
                    continue
                if probs:
                    report.append((f, i, 'WARN', '; '.join(probs) + ' - applied anyway'))
                if max_lines and not line_exempt(f, extra_exempt):         # dialogue box: at most max_lines lines
                    checked_cells += 1
                    n_lines = count_lines(t)
                    if n_lines > max_lines:
                        too_long += 1
                        long_files.add(f)
                        msg = 'translation has %d lines but the dialogue box fits %d' % (n_lines, max_lines)
                        if a.reject_too_long:
                            report.append((f, i, 'ERROR', msg + ' - kept Japanese'))
                            new.append(raw); f_bad += 1
                            continue
                        report.append((f, i, 'WARN', msg + ' - applied anyway (--reject-too-long refuses such lines)'))
                #if t.count('\n') > src.count('\n'):
                #    report.append((f, i, 'INFO', 'translation has more lines (%d) than the original (%d)'
                #                   % (t.count('\n') + 1, src.count('\n') + 1)))
                if ignore and not probs and locked(src) != locked(t):
                    ignored_only += 1                 # accepted only because of the ignored tokens
                new.append(encode(t)); f_ok += 1
                inh_ok_f += inherited
            open(os.path.join(a.out_dir, f), 'wb').write(write_mesg(m['header'], m['ids'], new))
        elif is_json_asset(data):
            items = read_json_asset(path)
            game_ids = {str(it['MsgIdName']) for it in items}
            for it in items:
                t, r = tr_of(it['MsgIdName'])
                if t is not None:
                    it['Message'] = t; f_ok += 1
            write_json_asset(items, os.path.join(a.out_dir, f))
        else:
            pr.step(f, 'skipped (unknown format)')
            continue
        found += inh_tried
        inherited_total += inh_ok_f
        parent_diff_total += parent_diff
        if parent is not None and (inh_tried or parent_diff):
            report.append((f, '', 'INFO', 'copy of %s: %d translations inherited from %s (identical Japanese), %d lines differ from %s '
                                           'and stay Japanese unless translated in this file' % (
                                               parent['name'], inh_tried, parent['name'], parent_diff, parent['name'])))
        for k_, r_ in rows.items():                       # translations that could never have been applied
            t_ = r_.get('translation') or ''
            if t_.strip():
                found += 1
                if k_ not in game_ids:
                    orphans += 1
                    report.append((f, k_, 'ERROR', 'id %s does not exist in the game file %s - translation ignored (%s)'
                                   % (k_, f, t_.strip()[:40])))
            elif t_:
                blanks += 1
                report.append((f, k_, 'INFO', 'translation cell holds only spaces/line breaks - treated as empty'))
        applied += f_ok; skipped += f_bad; touched += bool(f_ok or f_bad)
        pr.step(f, ('%d applied' % f_ok if f_ok else 'unchanged') + (' (%d inherited from %s)' % (inh_ok_f, parent['name']) if inh_ok_f else '')
                + (', %d REJECTED' % f_bad if f_bad else ''))
    write_xlsx(os.path.join(a.out_dir, 'repack_report.xlsx'), ['file', 'id', 'level', 'message'],
               [dict(zip(['file', 'id', 'level', 'message'], r)) for r in report], sheet='repack report',
               widths={'file': 24, 'id': 9, 'level': 9, 'message': 90}, styles={'message': 'wrap'}, auto_height=('message',))
    pr.finish('%d translations applied in %d files, %d rejected' % (applied, touched, skipped))
    print('  accounting: %d translated cells found in the tables = %d applied + %d rejected + %d with an id that is not in the game file%s'
          % (found, applied, skipped, orphans, '' if found == applied + skipped + orphans else
             '   <-- MISMATCH, please report this'))
    if max_lines:
        n_exempt = sum(1 for f in files if line_exempt(f, extra_exempt))
        print('  dialogue box (%d lines): %d translated dialogue cells checked, %d too long%s | %d UI/system files exempt'
              % (max_lines, checked_cells, too_long,
                 (' in %d files (%s)' % (len(long_files), ', '.join(sorted(long_files)[:6]) + (' ...' if len(long_files) > 6 else ''))) if too_long else '',
                 n_exempt))
        if too_long:
            print('    %s - see WARN/ERROR rows in %s' % ('refused (kept Japanese)' if a.reject_too_long else 'applied anyway',
                                                           'repack_report.xlsx'))
        un = unlisted_ui(files, extra_exempt)
        if un:
            print('    note: %s start with "UI" but are not on the exempt list, so they are checked as dialogue '
                  '(add --line-exempt NAME if they are UI text)' % ', '.join(un))
    if inherited_total or parent_diff_total:
        print('  copies: %d translations were inherited from the main file of a copy (identical Japanese there); %d lines of '
              'copies differ from their main file and stay Japanese until translated in the copy\'s own table'
              % (inherited_total, parent_diff_total))
    if jp_mismatch:
        print('  WARNING: %d translated rows have Japanese in the table that differs from the game file - if you sorted or '
              'filtered columns separately, translations may sit on the wrong lines (see the report)' % jp_mismatch)
    if blanks:
        print('  %d cells contain only spaces and were treated as empty' % blanks)
    if no_table:
        print('  %d of %d game files have no table in %s and stay Japanese%s'
              % (len(no_table), len(files), a.table_dir, (': ' + ', '.join(no_table)) if len(no_table) <= 8 else ''))
    if ignore:
        print('  %d applied translations differ from the Japanese in the ignored tokens (%s) only'
              % (ignored_only, ' '.join(ignore)))
    mp = os.path.join(a.src_dir, MAPPING_FILE)
    if os.path.isfile(mp):                            # bundle_tool's mapping travels with the patched files
        shutil.copyfile(mp, os.path.join(a.out_dir, MAPPING_FILE))
        print('  copied %s next to the patched files (bundle_tool repack finds it there)' % MAPPING_FILE)
    for r in report[:25]:
        print('  %s #%s %s: %s' % (r[0], r[1], r[2], r[3]))
    if len(report) > 25:
        print('  ... %d more in %s' % (len(report) - 25, os.path.join(a.out_dir, 'repack_report.xlsx')))
    elif report:
        print('  (full list: %s)' % os.path.join(a.out_dir, 'repack_report.xlsx'))


def cmd_check(a):
    """Dialogue-box check on the translation tables alone (no game files needed): list cells with too many lines."""
    path = a.table_dir
    if os.path.isfile(path):
        folder, names = os.path.dirname(path) or '.', [os.path.basename(path)]
    else:
        folder = path
        names = sorted(f for f in os.listdir(folder) if f.lower().endswith('.xlsx') and not f.startswith('~$')
                       and f.lower() != 'line_check.xlsx')
    extra = set(a.line_exempt or [])
    print('mesg_tool check: dialogue cells with more than %d lines in %d tables (%s); UI/system files are exempt'
          % (a.max_lines, len(names), folder))
    pr = Progress('Checking', len(names), a.progress, name_width=min(40, max([len(n) for n in names] + [24])))
    bad_rows, checked, files_checked, exempt_n, unreadable = [], 0, 0, 0, []
    for n in names:
        f = n[:-5]
        if line_exempt(f, extra):
            exempt_n += 1
            pr.step(f, 'exempt (UI/system file)')
            continue
        try:
            rows = read_table(os.path.join(folder, n))
        except (ValueError, KeyError, zipfile.BadZipFile, OSError) as ex:
            unreadable.append((f, str(ex)))
            pr.step(f, 'UNREADABLE: %s' % ex)
            continue
        files_checked += 1
        hit = 0
        for r in rows:
            t = (r.get('translation') or '')
            if not t.strip() or r.get('kind') == 'command':
                continue
            checked += 1
            k = count_lines(t)
            if k > a.max_lines:
                hit += 1
                bad_rows.append({'file': f, 'id': r.get('id'), 'speaker': r.get('speaker', ''), 'lines': k,
                                 'limit': a.max_lines, 'over_by': k - a.max_lines,
                                 'japanese_lines': count_lines(r.get('japanese') or ''), 'translation': t})
        pr.step(f, '%d dialogue cells with a translation%s' % (sum(1 for r in rows if (r.get('translation') or '').strip()),
                                                              (', %d TOO LONG' % hit) if hit else ''))
    pr.finish('%d translated dialogue cells checked in %d files: %d too long | %d UI/system files exempt'
              % (checked, files_checked, len(bad_rows), exempt_n))
    cols = ['file', 'id', 'speaker', 'lines', 'limit', 'over_by', 'japanese_lines', 'translation']
    for r in bad_rows[:12]:
        print('  %-14s #%-5s %d lines (%d over)  %s' % (r['file'], r['id'], r['lines'], r['over_by'],
                                                       r['translation'].replace('\n', ' / ')[:70]))
    if len(bad_rows) > 12:
        print('  ... %d more' % (len(bad_rows) - 12))
    write_xlsx(a.output, cols, bad_rows, sheet='too many lines',
               widths={'file': 22, 'id': 8, 'speaker': 16, 'lines': 7, 'limit': 7, 'over_by': 8, 'japanese_lines': 14, 'translation': 70},
               styles={'translation': 'wrap'}, auto_height=('translation',))
    print('  list written to %s (%d rows)' % (a.output, len(bad_rows)))
    un = unlisted_ui([n[:-5] for n in names], extra)
    if un:
        print('  note: %s start with "UI" but are not on the exempt list, so they were checked as dialogue '
              '(add --line-exempt NAME if they are UI text)' % ', '.join(un))
    for f, why in unreadable:
        print('  could not read %s.xlsx: %s' % (f, why))


def cmd_explain(a):
    """Show what repack would do with one row, and what is in the patched file."""
    ignore = list(dict.fromkeys(list(a.ignore_token or []) + (['$[僕]'] if a.no_pronoun_system else [])))
    f = a.file[:-5] if a.file.lower().endswith('.xlsx') else a.file
    path = os.path.join(a.src_dir, f)
    if not os.path.isfile(path):
        sys.exit('error: no game file %s in %s' % (f, a.src_dir))
    data = open(path, 'rb').read()
    if not is_mesg(data):
        sys.exit('error: %s is not a MESG file (explain handles MESG files only)' % f)
    m = read_mesg(path)
    texts = {str(i): decode(r) for i, r in zip(m['ids'], m['raws'])}
    key = str(a.id)
    print('%s  id %s' % (f, key))
    if key not in texts:
        sys.exit('  this id does not exist in the game file (it has ids %s ... %s)' % (m['ids'][0], m['ids'][-1]))
    src = texts[key]
    print('  Japanese       : %r' % src)
    print('  kind           : %s' % kind_of(f, src))
    tpath = os.path.join(a.table_dir, f + '.xlsx')
    if not os.path.exists(tpath):
        sys.exit('  no table %s - nothing would be applied' % tpath)
    table = read_table(tpath)
    mine = [(n + 2, r) for n, r in enumerate(table) if str(r['id']) == key]
    print('  table          : %s, %d row(s) with this id%s' % (tpath, len(mine), (' at sheet row ' + ', '.join(str(n) for n, _ in mine)) if mine else ''))
    if not mine:
        sys.exit('  no row with this id in the table - the translation is not read (was the id column changed or the row deleted?)')
    if len(mine) > 1:
        print('  WARNING        : duplicate ids - repack uses the LAST row (sheet row %d)' % mine[-1][0])
    row = mine[-1][1]
    t = (row.get('translation') or '').replace('\r\n', '\n').replace('\r', '\n')
    print('  translation    : %r' % t)
    if (row.get('japanese') or '').replace('\r\n', '\n').replace('\r', '\n') != src:
        print('  WARNING        : the Japanese cell in the table differs from the game file for this id: %r' % row.get('japanese'))
    print('  locked tokens  : Japanese %s | translation %s' % (dict(locked(src)) or 'none', dict(locked(t)) or 'none'))
    print('  ignoring       : %s' % (' '.join(ignore) or 'nothing (use --no-pronoun-system or --ignore-token to relax)'))
    if not t.strip():
        verdict = 'NOT APPLIED - the translation cell is empty' + (' (only spaces)' if t else '')
    elif kind_of(f, src) == 'command':
        verdict = 'NOT APPLIED - script command rows cannot be translated'
    else:
        probs = check_translation(src, t, ignore)
        verdict = ('NOT APPLIED - ' + '; '.join(probs)) if probs and not a.allow_mismatch else 'APPLIED'
    print('  repack verdict : %s' % verdict)
    if t.strip():
        n_lines = count_lines(t)
        ex = line_exempt(f, set(a.line_exempt or []))
        print('  lines          : %d in the translation, %d in the Japanese | dialogue box %s' % (
            n_lines, count_lines(src), 'not checked (UI/system file)' if ex else
            ('fits %d lines - OK' % a.max_lines if n_lines <= a.max_lines else 'fits only %d lines - TOO LONG' % a.max_lines)))
    if a.patched:
        pp = os.path.join(a.patched, f)
        if not os.path.isfile(pp):
            print('  patched file   : %s does not exist' % pp)
        else:
            pm = read_mesg(pp)
            ptxt = {str(i): decode(r) for i, r in zip(pm['ids'], pm['raws'])}
            cur = ptxt.get(key)
            state = 'the Japanese (unchanged)' if cur == src else ('your translation' if cur == t else 'something else')
            print('  in %s : %r -> %s' % (pp, cur, state))


def cmd_verify(a):
    files = list_assets(a.src_dir)
    print('mesg_tool verify: rebuilding every file and comparing bytes (%s)' % a.src_dir)
    pr = Progress('Verifying', len(files), a.progress)
    ok = bad = 0
    failed = []
    for f in files:
        path = os.path.join(a.src_dir, f)
        data = open(path, 'rb').read()
        if is_mesg(data):
            m = read_mesg(path)
            same = write_mesg(m['header'], m['ids'], m['raws']) == data
            same = same and all(encode(decode(r)) == r for r in m['raws'])
        elif is_json_asset(data):
            import tempfile
            tmp = tempfile.mktemp()
            write_json_asset(read_json_asset(path), tmp)
            same = open(tmp, 'rb').read() == data
            os.remove(tmp)
        else:
            pr.step(f, 'skipped (unknown format)')
            continue
        ok += same; bad += (not same)
        if not same:
            failed.append(f)
        pr.step(f, 'OK' if same else 'MISMATCH')
    pr.finish('byte-identical round trip: %d / %d%s' % (ok, ok + bad, (' - FAILED: ' + ', '.join(failed)) if failed else ''))


# ----------------------------------------------------------------------------- manifest
GROUPS = {
    'COM': 'Per-character conversation scene (~200 lines)',
    'STL': 'Pair/group story event',
    'YEE': 'Year-end / farewell scene',
    'RAN': 'Short per-character event',
    'REG': 'Long story chapter (rival-agency arc)',
    'DIL': 'General event/tutorial scenarios',
    'END': 'Ending scenario',
    'OPN': 'Opening monologue',
    'LIV': 'Debut live scenario',
    'VAL': 'Valentine scenario',
    'YEB': 'New Year / audition scenario',
    'LEA': 'Short scene',
    'ODR': 'Facility-upgrade events (contains script commands)',
    'CsAdvTitle': 'Chapter/event titles',
    'CharacterName': 'Speaker and group names',
    'Music': 'Song caption strings (JSON)',
}
SLOT = {'001': '杏夏', '002': '春', '003': '理王', '004': '紅葉', '005': '雪音', '006': '蓮', '007': '青葉',
        '008': '絃葉', '009': '菜花', '010': '柔', '011': '七海', '012': '日夏', '013': '麗美',
        '014': 'ナターリャ', '015': '実唯菜', '020': '愛莉', '021': '凪', '022': '亜珠花', '023': '湊',
        '024': '響季', '025': '桃果', '026': '花音', '027': '朝陽'}
KANJI = '\u4e00-\u9fff'
NOT_PEOPLE = {'登山客'}      # role words that look like 'short + full' name pairs


def person_names(src_dir):
    """short person names from CharacterName_ja (entry whose next id is the full name)."""
    p = os.path.join(src_dir, 'CharacterName_ja')
    if not os.path.exists(p):
        return []
    m = read_mesg(p)
    t = {i: decode(r) for i, r in zip(m['ids'], m['raws'])}
    names = set()
    for i, s in t.items():
        full = t.get(i + 1, '')
        if s.strip() and full != s and (full.endswith(s) or full.startswith(s)) and len(full) > len(s) \
                and any(c in full for c in ('\u3000', ' ', '・')) and not s.startswith('＠') \
                and s not in NOT_PEOPLE:
            names.add(s)
    names.add('螢')
    return sorted(names, key=len, reverse=True)


def mentions(names, text):
    c = collections.Counter()
    for n in names:
        pat = re.escape(n)
        if len(n) == 1:
            pat = '(?<![%s])%s(?![%s])' % (KANJI, pat, KANJI)
            if n == '柔':
                pat += '(?!らか)'
        c[n] += len(re.findall(pat, text))
    return c


def cmd_manifest(a):
    files = list_assets(a.src_dir)
    print('mesg_tool manifest: %s -> %s' % (a.src_dir, a.out_xlsx))
    names = person_names(a.src_dir)
    built = builtin_speakers()
    pr = Progress('Scanning', len(files), a.progress)
    rows = []
    for f in files:
        path = os.path.join(a.src_dir, f)
        data = open(path, 'rb').read()
        stem = re.sub(r'_ja$', '', f)
        grp = re.sub(r'_\d+$', '', stem)
        grp_key = grp if grp in GROUPS else grp.split('_')[0]
        if is_mesg(data):
            m = read_mesg(path)
            texts = [decode(r) for r in m['raws']]
            cat, n = m['category'], len(texts)
            idmin, idmax = (min(m['ids']), max(m['ids'])) if n else ('', '')
            ctrl = sum(1 for t in texts if '{{' in t)
            ph = sum(len(re.findall(r'\$[\[(]', t)) for t in texts)
            cmds = sum(1 for t in texts if kind_of(f, t) == 'command')
        else:
            items = read_json_asset(path)
            texts = [i['Message'] for i in items]
            cat, n, idmin, idmax, ctrl, ph, cmds = '-', len(texts), '', '', 0, 0, 0
        joined = '\n'.join(texts)
        mc = mentions(names, joined)
        top = [(k, v) for k, v in mc.most_common(4) if v > 0]
        m_ = re.search(r'_(\d{3})$', stem)
        primary = SLOT.get(m_.group(1), '') if m_ and grp in ('COM', 'YEE', 'RAN') else ''
        if stem == 'RAN_000':
            primary = '小夢'
        role = GROUPS.get(grp_key, 'UI strings' if f.startswith('UI') else '')
        note = []
        if cmds:
            note.append('%d script-command rows (locked)' % cmds)
        if stem == 'YEE_000':
            note.append('narration-only prologue (farewell summary)')
        if grp in ('COM', 'YEE', 'RAN') and mc.get('小夢', 0) >= 3 and primary != '小夢':
            note.append('小夢 appears %d times: third speaker likely, speaker map less reliable' % mc['小夢'])
        spk = ''
        if f in built:
            lab = [c for s_, c in built[f]['labels'] if s_]
            if lab:
                cc = collections.Counter(lab)
                spk = '%s (high %d%%, medium %d%%, low %d%%)' % (
                    built[f]['method'].split(' (')[0], *[round(100 * cc[k] / len(lab)) for k in ('high', 'medium', 'low')])
        rows.append({
            'file': f, 'group': grp_key, 'role_guess': role, 'category_id': cat, 'entries': n,
            'id_min': idmin, 'id_max': idmax, 'japanese_chars': sum(len(t) for t in texts),
            'rows_with_control_codes': ctrl, 'placeholder_count': ph,
            'primary_character': primary,
            'featured_characters': '; '.join('%s(%d)' % kv for kv in top),
            'speaker_labels': spk,
            'notes': '; '.join(note)})
        pr.step(f, '%d entries' % n)
    write_xlsx(a.out_xlsx, list(rows[0].keys()), rows, sheet='manifest',
               widths={'file': 24, 'role_guess': 44, 'featured_characters': 40, 'speaker_labels': 38, 'notes': 50})
    pr.finish('%d files, %d entries' % (len(rows), sum(int(r['entries']) for r in rows)))


# ----------------------------------------------------------------------------- main
def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    common = argparse.ArgumentParser(add_help=False)
    common.add_argument('--progress', choices=['auto', 'bar', 'lines', 'off'], default='auto',
                        help='progress display (auto: live bar on a terminal, one line per file when piped; off: summary only)')
    sp = ap.add_subparsers(dest='cmd', required=True)
    e = sp.add_parser('extract', parents=[common]); e.add_argument('src_dir')
    e.add_argument('table_dir', help='folder that receives one .xlsx per game file')
    e.add_argument('--speakers', help='use this speaker workbook (.xlsx with columns file, id, speaker, confidence) instead of the built-in map')
    e.add_argument('--no-speakers', action='store_true', help='leave the speaker columns empty')
    e.add_argument('--fresh', action='store_true', help='discard existing translations instead of merging them')
    r = sp.add_parser('repack', parents=[common]); r.add_argument('src_dir')
    r.add_argument('table_dir', help='folder with the translated .xlsx files'); r.add_argument('out_dir')
    r.add_argument('--allow-mismatch', action='store_true',
                   help='apply translations even when locked tokens differ (not recommended)')
    r.add_argument('--ignore-token', action='append', metavar='TOKEN',
                   help='a placeholder/token the translation does not have to contain, e.g. \'$[僕]\' (repeatable). '
                        'Any number of it, including none, is accepted')
    r.add_argument('--max-lines', type=int, default=DEFAULT_MAX_LINES,
                   help='dialogue box capacity: lines per cell allowed in dialogue files (default %d, 0 = no check; '
                        'UI/system files are exempt)' % DEFAULT_MAX_LINES)
    r.add_argument('--reject-too-long', action='store_true',
                   help='refuse translations with more lines than --max-lines (default: apply them but report)')
    r.add_argument('--line-exempt', action='append', metavar='NAME',
                   help='another file to exempt from the line limit, e.g. UIRom_ja (repeatable)')
    r.add_argument('--no-inherit-copies', action='store_true',
                   help='do not let a copy file (Name@where) reuse the translations of its main file Name')
    r.add_argument('--require-japanese-match', action='store_true',
                   help='refuse a translation whose row has different Japanese than the game file (catches sheets whose columns '
                        'were sorted separately, but also rejects rows where you edited the Japanese cell)')
    r.add_argument('--no-pronoun-system', action='store_true',
                   help="opt out of the game's Japanese first-person pronoun placeholder: same as --ignore-token '$[僕]'")
    k = sp.add_parser('check', parents=[common], help='list translations with more lines than the dialogue box fits')
    k.add_argument('table_dir', help='folder with the translation workbooks (or one .xlsx)')
    k.add_argument('--max-lines', type=int, default=DEFAULT_MAX_LINES)
    k.add_argument('--line-exempt', action='append', metavar='NAME')
    k.add_argument('-o', '--output', default='line_check.xlsx')
    x = sp.add_parser('explain', parents=[common], help='show what repack does with one row')
    x.add_argument('src_dir'); x.add_argument('table_dir'); x.add_argument('file'); x.add_argument('id')
    x.add_argument('--patched', help='folder with the repacked files, to show what is actually in them')
    x.add_argument('--max-lines', type=int, default=DEFAULT_MAX_LINES); x.add_argument('--line-exempt', action='append', metavar='NAME')
    x.add_argument('--allow-mismatch', action='store_true'); x.add_argument('--require-japanese-match', action='store_true'); x.add_argument('--ignore-token', action='append', metavar='TOKEN')
    x.add_argument('--no-pronoun-system', action='store_true')
    v = sp.add_parser('verify', parents=[common]); v.add_argument('src_dir')
    m = sp.add_parser('manifest', parents=[common]); m.add_argument('src_dir'); m.add_argument('out_xlsx')
    a = ap.parse_args()
    {'extract': cmd_extract, 'repack': cmd_repack, 'check': cmd_check, 'explain': cmd_explain, 'verify': cmd_verify, 'manifest': cmd_manifest}[a.cmd](a)


if __name__ == '__main__':
    main()

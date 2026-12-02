"""Rewrite the Access form text of the centred report grid.

  python3 transform.py live-form.txt build/form-final.txt build/GridModule.txt

The form is a continuous form, so every record gets the same Detail height.
The description is therefore shown as a measured two line preview (see the
GridPreview module) and the row is a fixed, comfortable height.
"""

import re
import sys
import uuid

NAVY = 5651494      # #263C56  header band
TEAL = 10726710     # #36ADA3  accent
WHITE = 16777215
ALT = 16446961      # #F1F5FA  alternate row
INK = 4929318       # #26374B  primary text
MUTED = 8350554     # #5A6B7F  secondary text
HAIRLINE = 14475734  # #D6E1DC

ROW_H = 760
CELL_TOP, CELL_H = 250, 260
DESC_TOP, DESC_H = 90, 580
HEADER_H = 420
LABEL_TOP, LABEL_H = 90, 240
CHECK_SIZE = 235
CHECK_TOP = 262

# name, header label, design width, minimum width
COLUMNS = [
    ('colPermitNumber',    'Label42', 1400, 900),
    ('colWorkOrderNumber', 'Label41', 1450, 900),
    ('colActionList',      'Label40', 700, 520),
    ('colProgress',        'Label39', 900, 620),
    ('colPriority',        'Label38', 1200, 800),
    ('colActualStart',     'Label37', 1500, 900),
    ('colProjectName',     'Label36', 1800, 1000),
    ('colDescription',     'Label35', 6000, 1800),
    ('colDepartmentName',  'Label34', 1800, 1000),
    ('colLocationTag',     'Label33', 1900, 1000),
    ('colJalaliDate',      'Label32', 1300, 900),
    ('colReportDate',      'Label31', 1300, 900),
    ('colReportID',        'Label30', 600, 420),
]
TOTAL = sum(c[2] for c in COLUMNS)

# Controls that exist only to sort or filter, or that are datasheet leftovers.
HIDDEN = [
    'colDepartmentID',
    'colDescriptionSort',
    'lblcolPriority',
    'lblcolProgress',
    'lblcolActionList',
]

TIP = ('"Double-click to open the full report / '
       '\u0628\u0631\u0627\u06cc \u0645\u0634\u0627\u0647\u062f\u0647 \u0648 '
       '\u0648\u06cc\u0631\u0627\u06cc\u0634 \u06a9\u0627\u0645\u0644\u060c '
       '\u062f\u0648\u0628\u0627\u0631 \u06a9\u0644\u06cc\u06a9 \u06a9\u0646\u06cc\u062f"')


def lead(line):
    return len(line) - len(line.lstrip(' '))


def find_line(lines, pattern, start=0, end=None):
    end = len(lines) if end is None else end
    rx = re.compile(pattern)
    for i in range(start, end):
        if rx.search(lines[i]):
            return i
    return -1


def block_start(lines, index):
    for i in range(index, -1, -1):
        s = lines[i].strip()
        if s == 'Begin' or s.startswith('Begin '):
            if lead(lines[i]) < lead(lines[index]):
                return i
    raise ValueError('no block start above line %d' % index)


def block_end(lines, start):
    close = ' ' * lead(lines[start]) + 'End'
    for i in range(start + 1, len(lines)):
        if lines[i].rstrip() == close:
            return i
    raise ValueError('no End for block at line %d' % start)


def find_control(lines, name, start=0):
    at = find_line(lines, r'^\s*Name ="%s"$' % re.escape(name), start)
    if at < 0:
        raise ValueError('control %s not found' % name)
    begin = block_start(lines, at)
    return begin, block_end(lines, begin)


def set_prop(lines, begin, end, key, value):
    indent = ' ' * (lead(lines[begin]) + 4)
    for i in range(begin + 1, end):
        if lines[i].startswith(indent + key + ' ='):
            lines[i] = indent + key + ' =' + value
            return
    lines.insert(begin + 1, indent + key + ' =' + value)


def drop_prop(lines, begin, end, key):
    indent = ' ' * (lead(lines[begin]) + 4)
    for i in range(begin + 1, end):
        if lines[i].startswith(indent + key + ' ='):
            del lines[i]
            return True
    return False


def find_section(lines, title):
    at = find_line(lines, r'^\s*Begin %s$' % title)
    if at < 0:
        raise ValueError('section %s not found' % title)
    return at, block_end(lines, at)


def flatten_wrappers(lines, begin, end):
    """Remove anonymous Begin/End groups that re-run Access auto layout."""
    while True:
        at = find_line(lines, r'^ {%d}Begin$' % (lead(lines[begin]) + 4), begin + 1, end)
        if at < 0:
            return
        close = block_end(lines, at)
        del lines[close]
        del lines[at]
        end -= 2


def add_rectangle(lines, section_begin, section_end, name, top, height, colour):
    """Insert a filled hairline strip as the first child of a section.

    A Rectangle control is only valid inside an auto layout group, so the strip
    is a borderless, caption-less label instead.
    """
    child = find_line(lines, r'^\s*Begin ', section_begin + 1, section_end)
    if child < 0:
        raise ValueError('no children in section at %d' % section_begin)
    indent = ' ' * lead(lines[child])
    inner = indent + '    '
    guid = '0x' + uuid.uuid4().hex
    block = [
        indent + 'Begin Label',
        inner + 'OverlapFlags =85',
        inner + 'BackStyle =1',
        inner + 'OldBorderStyle =0',
        inner + 'BorderStyle =0',
        inner + 'BackColor =%d' % colour,
        inner + 'Caption =""',
        inner + 'Left =0',
        inner + 'Top =%d' % top,
        inner + 'Width =%d' % TOTAL,
        inner + 'Height =%d' % height,
        inner + 'Name ="%s"' % name,
        inner + 'GUID = Begin',
        inner + '    ' + guid,
        inner + 'End',
        indent + 'End',
    ]
    lines[child:child] = block


def hide_small_captions(lines):
    """The 100 x 100 labels nested in each text box are datasheet headers."""
    at = 0
    while True:
        at = find_line(lines, r'^\s*Begin Label$', at)
        if at < 0:
            return
        end = block_end(lines, at)
        body = lines[at:end]
        if any(l.strip() in ('Width =100',) for l in body) and \
                any(l.strip() in ('Height =100',) for l in body):
            set_prop(lines, at, end, 'Visible', '0')
            end = block_end(lines, at)
        at = end + 1


def main(src, dst, code_path):
    data = open(src, 'rb').read()
    text = data.decode('utf-16-le')
    if text.startswith('\ufeff'):
        text = text[1:]
    lines = text.split('\r\n')
    cut = lines.index('CodeBehindForm')
    del lines[cut:]

    lines = [l for l in lines if not l.startswith('Checksum')]
    lines = [l for l in lines if not l.strip().startswith('LayoutCached')]

    # remove the compact / expand toggle and its event handler
    at = find_line(lines, r'^\s*Name ="cmdRowHeight"$')
    if at >= 0:
        begin = block_start(lines, at)
        end = block_end(lines, begin)
        del lines[begin:end + 1]

    form_at, form_end = find_section(lines, 'Form')
    set_prop(lines, form_at, form_end, 'Width', str(TOTAL))
    set_prop(lines, form_at, form_end, 'ScrollBars', '2')
    set_prop(lines, form_at, form_end, 'RecordSelectors', '0')
    set_prop(lines, form_at, form_end, 'NavigationButtons', '0')
    set_prop(lines, form_at, form_end, 'DividingLines', '0')
    set_prop(lines, form_at, form_end, 'AllowAdditions', '0')
    set_prop(lines, form_at, form_end, 'DefaultView', '1')
    set_prop(lines, form_at, form_end, 'RecordLocks', '0')
    drop_prop(lines, form_at, form_end, 'Right')
    drop_prop(lines, form_at, form_end, 'Bottom')

    header_at, header_end = find_section(lines, 'FormHeader')
    flatten_wrappers(lines, header_at, header_end)
    header_at, header_end = find_section(lines, 'FormHeader')
    set_prop(lines, header_at, header_end, 'Height', str(HEADER_H))
    set_prop(lines, header_at, header_end, 'BackColor', str(NAVY))

    detail_at, detail_end = find_section(lines, 'Section')
    flatten_wrappers(lines, detail_at, detail_end)
    detail_at, detail_end = find_section(lines, 'Section')
    set_prop(lines, detail_at, detail_end, 'Height', str(ROW_H))
    set_prop(lines, detail_at, detail_end, 'BackColor', str(WHITE))
    set_prop(lines, detail_at, detail_end, 'AlternateBackColor', str(ALT))

    left = 0
    checkbox_centre = None
    for name, header_name, width, _minimum in COLUMNS:
        hb, he = find_control(lines, header_name)
        set_prop(lines, hb, he, 'Left', str(left))
        set_prop(lines, hb, he, 'Width', str(width))
        set_prop(lines, hb, he, 'Top', str(LABEL_TOP))
        set_prop(lines, hb, he, 'Height', str(LABEL_H))
        set_prop(lines, hb, he, 'BackStyle', '0')
        set_prop(lines, hb, he, 'FontName', '"Tahoma"')
        set_prop(lines, hb, he, 'FontSize', '9')
        set_prop(lines, hb, he, 'FontWeight', '700')
        set_prop(lines, hb, he, 'ForeColor', str(WHITE))
        set_prop(lines, hb, he, 'TextAlign', '2')

        db, de = find_control(lines, name)
        set_prop(lines, db, de, 'Left', str(left))
        set_prop(lines, db, de, 'Width', str(width))
        set_prop(lines, db, de, 'FontName', '"Tahoma"')
        set_prop(lines, db, de, 'FontSize', '9')
        set_prop(lines, db, de, 'FontWeight', '400')
        set_prop(lines, db, de, 'ForeColor', str(MUTED if name == 'colReportID' else INK))
        set_prop(lines, db, de, 'BackStyle', '0')
        set_prop(lines, db, de, 'OldBorderStyle', '0')
        set_prop(lines, db, de, 'TextAlign', '2')
        set_prop(lines, db, de, 'LeftMargin', '80')
        set_prop(lines, db, de, 'RightMargin', '80')
        set_prop(lines, db, de, 'TopMargin', '20')
        set_prop(lines, db, de, 'BottomMargin', '20')

        if name == 'colActionList':
            # a check box has no text alignment, border style or back style
            drop_prop(lines, db, de, 'TextAlign')
            drop_prop(lines, db, de, 'OldBorderStyle')
            drop_prop(lines, db, de, 'BackStyle')
            drop_prop(lines, db, de, 'FontName')
            drop_prop(lines, db, de, 'FontSize')
            drop_prop(lines, db, de, 'FontWeight')
            drop_prop(lines, db, de, 'ForeColor')
            drop_prop(lines, db, de, 'LeftMargin')
            drop_prop(lines, db, de, 'RightMargin')
            drop_prop(lines, db, de, 'TopMargin')
            drop_prop(lines, db, de, 'BottomMargin')
            checkbox_centre = left + (width - CHECK_SIZE) // 2
            set_prop(lines, db, de, 'Left', str(checkbox_centre))
            set_prop(lines, db, de, 'Width', str(CHECK_SIZE))
            set_prop(lines, db, de, 'Top', str(CHECK_TOP))
            set_prop(lines, db, de, 'Height', str(CHECK_SIZE))
        elif name == 'colDescription':
            set_prop(lines, db, de, 'Top', str(DESC_TOP))
            set_prop(lines, db, de, 'Height', str(DESC_H))
            set_prop(lines, db, de, 'TextAlign', '3')
            set_prop(lines, db, de, 'ScrollBars', '0')
            set_prop(lines, db, de, 'EnterKeyBehavior', '0')
            set_prop(lines, db, de, 'LeftMargin', '140')
            set_prop(lines, db, de, 'RightMargin', '140')
            set_prop(lines, db, de, 'TopMargin', '60')
            set_prop(lines, db, de, 'BottomMargin', '60')
            set_prop(lines, db, de, 'ControlSource', '"DescriptionPreviewText"')
            set_prop(lines, db, de, 'ControlTipText', TIP)
        else:
            set_prop(lines, db, de, 'Top', str(CELL_TOP))
            set_prop(lines, db, de, 'Height', str(CELL_H))

        left += width

    for name in HIDDEN:
        db, de = find_control(lines, name)
        set_prop(lines, db, de, 'Visible', '0')

    hide_small_captions(lines)

    # keep the geometry of the two new strips in sync with the form width
    header_at, header_end = find_section(lines, 'FormHeader')
    add_rectangle(lines, header_at, header_end, 'lnHeaderAccent', HEADER_H - 12, 12, TEAL)
    detail_at, detail_end = find_section(lines, 'Section')
    add_rectangle(lines, detail_at, detail_end, 'lnRowDivider', ROW_H - 12, 12, HAIRLINE)

    module = open(code_path, encoding='utf-8').read().replace('\r\n', '\n').rstrip('\n').split('\n')
    out = lines + [
        'CodeBehindForm',
        'Attribute VB_GlobalNameSpace = False',
        'Attribute VB_Creatable = True',
        'Attribute VB_PredeclaredId = True',
        'Attribute VB_Exposed = False',
    ] + module
    final = '\r\n'.join(out) + '\r\n'
    open(dst, 'wb').write(b'\xff\xfe' + final.encode('utf-16-le'))
    print('width %d, lines %d, controls %d' %
          (TOTAL, len(out), sum(1 for l in out if l.strip().startswith('Name ='))))


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2], sys.argv[3])

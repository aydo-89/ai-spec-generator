"""Offline round-trip checks: synthetic sample log -> spec workbook -> reload.

Every workbook is built in memory from invented data. The model client is a
stub, so no network call can happen; by default it raises, which exercises the
deterministic fallback path.
"""
import json
import os
import random
import subprocess
import sys
import time
from datetime import datetime
from io import BytesIO
from pathlib import Path
from types import SimpleNamespace

import pytest
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from ai_spec_processor import CATEGORY_KEYS, AISpecProcessor, cell_text  # noqa: E402

HEADERS = ['Sample Name', 'Season', 'Gender', 'Sample Order No.', 'Customer',
           'Factory ref #', 'Upper', 'Lining', 'Sole (ref # only)']

# Same cells, labels, placeholders and merges as the blank spec template.
TEMPLATE_CELLS = {
    'A1': 'Season Created:', 'B1': ' Fill season, fill gender',
    'A3': 'SKU', 'B3': '(fill SKU #)', 'D3': 'width: M (B)',
    'G3': ' SAMPLE NAME', 'K3': 'Color: ', 'L3': 'fill color name',
    'G4': 'Last : ', 'K4': 'Color code: ',
    'A5': 'Factory Ref #', 'B5': '(fill factory reference #)',
    'F6': 'Upper:', 'H6': 'fill upper material here',
    'F8': 'Trim:', 'H8': 'fill any trim materials here',
    'F9': 'Lining:', 'H9': 'fill any lining material here',
    'F10': 'Sock (topcover):', 'H10': 'fill any sock materials here',
    'F11': 'Sock Label:', 'H11': 'fill any sock label or sock print materials here',
    'F12': 'Insole:', 'H12': 'fill any insole materials here',
    'F13': 'Midsole:', 'H13': 'fill any midsole materials here',
    'F14': 'Outsole:', 'H14': 'fill any outsole materials here',
    'F15': 'Outsole Treatment:',
    'H15': 'fill if it is textile flocked, textile covered for outsole.  If nothing, leave blank',
    'F16': 'Detail Stitching:', 'H16': 'fill any detail stitching here',
    'F17': 'Reg Stitching:', 'H17': 'fill regular stitching color here',
    'F18': 'Hardware:', 'H18': 'fill any hardware number or finish colors here',
    'F19': 'Other:', 'F21': 'Content Label:', 'A23': 'BOXED PROGRAM',
    'F23': 'Content to state:', 'A26': 'Notes:', 'B26': '(fill sample number here)',
}
TEMPLATE_MERGES = ['B1:N1', 'B3:C3', 'G3:J3', 'L3:N3', 'B5:C5', 'B26:N27'] + [
    f'H{r}:N{r}' for r in (6, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19)]


def to_buffer(wb):
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def make_book(sheets):
    wb = Workbook()
    wb.remove(wb.active)
    for title, rows in sheets.items():
        ws = wb.create_sheet(title)
        for r in rows:
            ws.append(r)
            for cell in ws[ws.max_row] if r else ():
                if isinstance(cell.value, str):
                    cell.data_type = 's'  # keep "=..." as typed text, not a formula
    return to_buffer(wb)


def make_template(edit=None):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Spec Template'
    for ref, val in TEMPLATE_CELLS.items():
        ws[ref] = val
    for rng in TEMPLATE_MERGES:
        ws.merge_cells(rng)
    if edit:
        edit(ws)
    return to_buffer(wb)


def make_log(*samples, title_row=True, headers=HEADERS):
    rows = [['Synthetic log'] + [None] * (len(headers) - 1)] if title_row else []
    rows.append(headers)
    rows += [[s.get(h) for h in headers] for s in samples]
    return make_book({'Slippers': rows})


def sample(**kw):
    base = {'Sample Name': 'Alpha', 'Season': 'F26', 'Gender': 'Womens',
            'Sample Order No.': 'SO-1', 'Factory ref #': 'FR-1', 'Upper': 'Brown Suede',
            'Sole (ref # only)': 'Rubber sheet'}
    names = {'name': 'Sample Name', 'order': 'Sample Order No.', 'factory': 'Factory ref #',
             'sole': 'Sole (ref # only)'}
    base.update({names.get(k, k.capitalize()): v for k, v in kw.items()})
    return base


class StubClient:
    """Stands in for openai.OpenAI. Replies in order, then raises."""

    def __init__(self, *replies):
        self.replies = list(replies)
        self.prompts = []
        self.chat = SimpleNamespace(completions=SimpleNamespace(create=self._create))

    def _create(self, **kw):
        self.prompts.append(kw['messages'][0]['content'])
        if not self.replies:
            raise RuntimeError('offline')
        reply = self.replies.pop(0)
        text = reply if isinstance(reply, str) else json.dumps(reply)
        return SimpleNamespace(choices=[SimpleNamespace(message=SimpleNamespace(content=text))])


def processor(bom=None, replies=()):
    p = AISpecProcessor('not-a-key')
    p.client = StubClient(*replies)
    if bom is not None:
        sheets = bom if isinstance(bom, dict) else {'Materials': [['SPEC REF']] + [[m] for m in bom]}
        assert p.load_bom(make_book(sheets))
    return p


def run(*samples, bom=None, replies=(), template=None, **log_kw):
    result = processor(bom, replies).process_spec_sheets(
        make_log(*samples, **log_kw), template or make_template())
    assert result.success, result.errors
    return result, load_workbook(BytesIO(result.output_file))


def only(*samples, **kw):
    result, wb = run(*samples, **kw)
    assert not result.errors, result.errors
    assert len(wb.sheetnames) == 1
    return wb.worksheets[0]


FULL = sample(
    name='Trail Moc', season='S27', gender='Mens', order='SO-0042', factory='NANJING-07',
    upper='Upper: W9001 Brown Cow Suede, 1.2mm\nTrim: Rawhide lace, tan\nHardware: HX-11 brass eyelet\n'
          'Detail stitching: Ecru 0.8mm\nAssembly stitching: M63 - 360\nSwing tag: kraft',
    lining='Tan microfiber',
    sole='Midsole: EVA 5mm\nInsole: Board 2 mm\nOutsole: Black TPR, 4mm\n'
         'Outsole treatment: textile flocked\nSock (topcover): Tan microfiber\nSock label: Gold foil')


@pytest.mark.parametrize('committed', [False, True])
def test_full_sample_round_trip_is_exact(committed):
    # Also check the blank template shipped with the repo, so the two cannot drift apart.
    template = BytesIO((ROOT / 'Spec Template (1).xlsx').read_bytes()) if committed else None
    ws = only(FULL, template=template, bom=['W9001 Brown Cow Suede, 1.2 mm', 'Black TPR, 4 mm'])
    expected = {
        'B1': 'S27, Mens', 'B3': None, 'G3': 'Trail Moc', 'L3': 'Brown', 'B5': 'NANJING-07',
        'H6': 'W9001 Brown Cow Suede, 1.2 mm', 'H8': 'Rawhide lace, tan', 'H9': 'Tan microfiber',
        'H10': 'Tan microfiber', 'H11': 'Gold foil', 'H12': 'Board 2 mm', 'H13': 'EVA 5mm',
        'H14': 'Black TPR, 4 mm', 'H15': 'textile flocked', 'H16': 'Ecru 0.8mm',
        'H17': 'M63 - 360', 'H18': 'HX-11 brass eyelet', 'H19': 'Swing tag: kraft',
        'B26': 'SO-0042',
    }
    assert {ref: ws[ref].value for ref in expected} == expected
    # Labels, fixed text and merges are untouched.
    for ref, val in TEMPLATE_CELLS.items():
        if ref not in expected:
            assert ws[ref].value == val
    assert {str(m) for m in ws.merged_cells.ranges} >= set(TEMPLATE_MERGES)


def test_output_does_not_depend_on_hash_seed():
    code = ("import sys; sys.path.insert(0, 'tests'); import test_spec_roundtrip as t\n"
            "bom = [f'{c} {m} {n}' for c in ('Brown','Black','Tan') for m in ('Suede','Felt') for n in ('Soft','Firm')]\n"
            "_, wb = t.run(t.sample(upper='Brown Suede', lining='Felt'), t.FULL, bom=bom)\n"
            "print([(w.title, [[c.value for c in r] for r in w.iter_rows()]) for w in wb])")
    outs = {subprocess.run([sys.executable, '-c', code], cwd=ROOT, check=True, capture_output=True, text=True,
                           env={**os.environ, 'PYTHONHASHSEED': str(s)}).stdout for s in range(5)}
    assert len(outs) == 1 and 'Trail Moc' in outs.pop()


# --- blanks, numbers and text fidelity -------------------------------------

def test_blank_values_leave_blank_cells():
    ws = only(sample(season=None, factory=None, order=None, sole=None))
    assert ws['B1'].value == 'Womens'
    assert ws['H6'].value == 'Brown Suede'
    for ref in ['B3', 'B5', 'B26'] + [f'H{r}' for r in range(8, 20)]:
        assert ws[ref].value is None, ref
    text = [str(c.value).lower() for row in ws.iter_rows() for c in row if c.value is not None]
    assert not [t for t in text if 'nan' in t or 'fill' in t]


def test_blank_rows_make_no_sheet_and_unnamed_sample_is_reported():
    result, wb = run(sample(), {}, sample(name=None, order='SO-9'))
    assert result.samples_processed == result.total_samples == 2
    assert len(wb.sheetnames) == 2
    ws = wb.worksheets[1]
    assert ws['B26'].value == 'SO-9' and ws['G3'].value is None
    assert any('name' in e.lower() for e in result.errors)


def test_numeric_ids_keep_integer_form_and_text_is_verbatim():
    _, wb = run(sample(name=1001, order=12345, factory='007'),
                sample(name='B', order=None, factory=88),
                sample(name='C', season='N/A', order=datetime(2026, 5, 1)))
    a, b, c = wb.worksheets
    assert (a['G3'].value, a['B26'].value, a['B5'].value) == ('1001', '12345', '007')
    assert b['B5'].value == '88'
    assert c['B1'].value == 'N/A, Womens' and c['B26'].value == '2026-05-01'


def test_formula_like_and_control_text_is_stored_as_text():
    ws = only(sample(name='=1+1', upper='=HYPERLINK("x") suede', factory='#N/A ref'))
    assert ws['G3'].value == '=1+1' and ws['G3'].data_type == 's'
    assert ws['H6'].data_type == 's'
    # _x000B_ and _x000D_ are how a worksheet carries a vertical tab and a carriage return.
    ws = only(sample(upper='Upper: Brown_x000B_ Suede_x000D_\nTrim: lace_x000D_', sole=None))
    assert (ws['H6'].value, ws['H8'].value) == ('Brown Suede', 'lace')


def test_sole_and_header_variants():
    headers = ['sample name ', 'Season', 'Gender', 'Sample Order No.', 'Factory Ref #', 'UPPER', 'Sole']
    row = dict(zip(headers, ['Alpha', 'F26', 'Womens', 'SO-1', 'FR-1', 'Tan felt', 'Black TPR']))
    for title_row in (True, False):
        ws = only(row, headers=headers, title_row=title_row)
        assert [ws[r].value for r in ('G3', 'B5', 'H6', 'H14')] == ['Alpha', 'FR-1', 'Tan felt', 'Black TPR']
    ws = only({**sample(sole=None), 'Sole': 'Black TPR'}, headers=HEADERS + ['Sole'])
    assert ws['H14'].value == 'Black TPR'


# --- workbook structure ----------------------------------------------------

def test_tab_names_are_valid_and_unique():
    long = 'An Extremely Long Sample Name For Testing'
    names = [long, long, 'x' * 31, 'x' * 31, 'dup', 'DUP', "'quoted'", 'a/b:c', 'Spec Template']
    result, wb = run(*[sample(name=n) for n in names])
    assert not result.errors
    assert [ws['G3'].value for ws in wb] == names
    assert len({t.lower() for t in wb.sheetnames}) == len(names)
    assert all(0 < len(t) <= 31 and t.strip("'") == t for t in wb.sheetnames)


def test_unread_log_sheets_are_reported():
    rows = [HEADERS, [sample().get(h) for h in HEADERS]]
    p = processor()
    result = p.process_spec_sheets(make_book({'Slippers': rows, 'Boots': rows, 'Readme': [['hello']]}),
                                   make_template())
    assert result.success and result.samples_processed == 1
    assert [e for e in result.errors if 'Boots' in e and 'Readme' not in e]


def test_log_without_samples_fails_clearly():
    result = processor().process_spec_sheets(make_log(), make_template())
    assert not result.success and 'sample' in result.errors[0].lower()


def test_moved_template_rows_are_followed_and_mapping_does_not_leak():
    def swap(ws):
        ws['F18'], ws['F19'] = 'Other:', 'Hardware:'
        ws['H18'], ws['H19'] = None, 'fill any hardware number or finish colors here'
    p = processor()
    log = lambda: make_log(sample(upper='Upper: Felt\nHardware: Brass ring\nSwing tag: kraft'))
    moved = load_workbook(BytesIO(p.process_spec_sheets(log(), make_template(swap)).output_file)).active
    assert (moved['H18'].value, moved['H19'].value) == ('Swing tag: kraft', 'Brass ring')
    normal = load_workbook(BytesIO(p.process_spec_sheets(log(), make_template()).output_file)).active
    assert (normal['H18'].value, normal['H19'].value) == ('Brass ring', 'Swing tag: kraft')


# --- deterministic parsing -------------------------------------------------

@pytest.mark.parametrize('upper,sole,expected', [
    ('Upper: Felt', 'Midsole: EVA 5mm', {'Upper': 'Felt', 'Midsole': 'EVA 5mm'}),
    ('Upper: Felt', 'Outsole: TPR, 4mm, black', {'Upper': 'Felt', 'Outsole': 'TPR, 4mm, black'}),
    ('Brown Suede - lining: Microfiber, Color: Tan', '',
     {'Upper': 'Brown Suede', 'Lining': 'Microfiber, Color: Tan'}),
    ('Felt\nLining: Pile\nColor: Tan', 'Crepe', {'Upper': 'Felt', 'Lining': 'Pile; Color: Tan', 'Outsole': 'Crepe'}),
    ('Upper: Felt\nUpper: Suede', '', {'Upper': 'Felt; Suede'}),
    ('Assembly stitching:\nMain sole and upper: 360\nSwing tag: kraft', '',
     {'Reg Stitching': 'Main sole and upper: 360; Swing tag: kraft'}),
    ('Suede, Felt', 'TPR, Cork', {'Upper': 'Suede', 'Outsole': 'TPR',
                                  'Other': 'Upper material: Felt; Sole material: Cork'}),
    ('Upper: PU', '', {'Upper': 'PU'}),
    ('Upper material: Felt\nTrims: lace', 'Outsole material: TPR', {'Upper': 'Felt', 'Trim': 'lace', 'Outsole': 'TPR'}),
    ('Lining/sock: Pile\nHardware (eyelet): brass', '',
     {'Lining': 'Lining/sock: Pile', 'Hardware': 'Hardware (eyelet): brass'}),
    ('- Upper: Felt\n2. Lining: Pile\n\u2022 Trim: lace', '', {'Upper': 'Felt', 'Lining': 'Pile', 'Trim': 'lace'}),
    ('', 'Midsole 5mm: EVA\nOutsole: TPR', {'Midsole': 'Midsole 5mm: EVA', 'Outsole': 'TPR'}),
    ('Vamp: Suede\nQuarter: Felt', 'Unit: TX-9\nColor: Black',
     {'Upper': 'Vamp: Suede; Quarter: Felt', 'Outsole': 'Unit: TX-9; Color: Black'}),
    ('Vamp: Suede\nLining: Pile', '', {'Upper': 'Vamp: Suede', 'Lining': 'Pile'}),
    ('Upper: Suede  Lining: Pile / Trim: lace. Hardware: brass', '',
     {'Upper': 'Suede', 'Lining': 'Pile', 'Trim': 'lace', 'Hardware': 'brass'}),
    ('Brown Suede / Lining: Pile', '', {'Upper': 'Brown Suede', 'Lining': 'Pile'}),
    ('Reg stitching: Main sole and upper: 360', '', {'Reg Stitching': 'Main sole and upper: 360'}),
    ('Upper: Suede\nLining + Sock: Pile', '', {'Upper': 'Suede', 'Lining': 'Lining + Sock: Pile'}),
    ('Upper: Suede\nLining, Sock: Pile', '', {'Upper': 'Suede', 'Lining': 'Lining, Sock: Pile'}),
    ('Upper: Suede 1.2mm/Lining: Pile', '', {'Upper': 'Suede 1.2mm', 'Lining': 'Pile'}),
    ('Upper: brown suede lining: tan pile', 'Outsole: TPR midsole: EVA',
     {'Upper': 'brown suede', 'Lining': 'tan pile', 'Outsole': 'TPR', 'Midsole': 'EVA'}),
    ('Upper: Suede\nAssembly stitching:\nUpper: 360\nOutsole: M63', 'TPR',
     {'Upper': 'Suede', 'Reg Stitching': 'Upper: 360; Outsole: M63', 'Outsole': 'TPR'}),
    ('Upper: Suede\nStitching:\nVamp: M63-360\nSole: tan M20', 'TPR',
     {'Upper': 'Suede', 'Reg Stitching': 'Vamp: M63-360; Sole: tan M20', 'Outsole': 'TPR'}),
    ('Assembly stitching:\nUpper: Suede', '', {'Upper': 'Suede'}),
    ('Lining: Pile\nHeel tab:\nBlack TPU', '', {'Lining': 'Pile', 'Other': 'Heel tab: Black TPU'}),
    ('', '', {}),
])
def test_fallback_parser_keeps_everything(upper, sole, expected):
    assert processor()._regex_parse_materials(upper, sole) == expected


@pytest.mark.parametrize('parsed,expected', [
    ({'Lining': 'Tan felt', 'Sock (topcover)': 'Tan felt', 'Other': 'Tan felt'},
     {'Lining': 'Tan felt', 'Sock (topcover)': 'Tan felt'}),
    ({'Upper': 'Suede with moc stitch'}, {'Upper': 'Suede with moc stitch'}),
    ({'Upper': 'Suede, please match swatch, 3mm'}, {'Upper': 'Suede', 'Notes': 'Upper: please match swatch, 3mm'}),
    ({'Other': 'Please advise width'}, {'Notes': 'Please advise width'}),
    ({'Other': 'Ball stitching: ecru; Tag: kraft'},
     {'Detail Stitching': 'Ball stitching: ecru', 'Other': 'Tag: kraft'}),
    ({'Reg Stitching': 'tan', 'Other': 'Sock stitch: ecru'}, {'Reg Stitching': 'tan; Sock stitch: ecru'}),
])
def test_post_processing_moves_but_never_drops(parsed, expected):
    assert processor()._post_process_materials(parsed) == expected


# --- material matching -----------------------------------------------------

@pytest.mark.parametrize('raw,bom,expected,method', [
    # Wrong code, colour, thickness or unit must never be substituted.
    ('W9002 Brown Cow Suede', ['W9001 Brown Cow Suede'], None, 'no_match'),
    ('Minnow Black Cow Suede Leather', ['Minnow Brown Cow Suede Leather'], None, 'no_match'),
    ('Microfiber foam backing 5mm', ['Microfiber foam backing 3mm'], None, 'no_match'),
    ('Microfiber foam backing 5mm', ['Microfiber foam backing 5cm'], None, 'no_match'),
    ('Microfiber foam 1.2mm', ['Microfiber foam 1.4mm'], None, 'no_match'),
    # One code used for several colours.
    ('MB2 color black', ['MB2 color black', 'MB2 color tan'], 'MB2 color black', 'exact'),
    ('MB2 black', ['MB2 color black', 'MB2 color tan'], 'MB2 color black', 'exact'),
    ('MB2 red', ['MB2 color black', 'MB2 color tan'], None, 'no_match'),
    ('MB2', ['MB2 color black', 'MB2 color tan'], None, 'no_match'),
    # Several codes in one value.
    ('W9001 suede / W211 felt', ['W9001 suede', 'W211 felt'], None, 'no_match'),
    # A generic BOM entry must not swallow a specific description.
    ('recycled faux fur long pile', ['faux fur'], None, 'no_match'),
    # Codes do not excuse other lost words, and cross-references are not codes.
    ('MB2 color whiskey', ['MB2 color caribou'], None, 'no_match'),
    ('HB9 tan faux fur with foam backing', ['HB9 tan faux fur'], None, 'no_match'),
    ('W9001 grey suede', ['Logo label grey (grey to match W9001)'], None, 'no_match'),
    ('EVA9022', ['BF-90001 ornament, use on ref EVA9022'], None, 'no_match'),
    # The BOM entry must not contradict or add to what the vendor stated.
    ('Brown suede', ['Brown faux suede'], None, 'no_match'),
    ('Brown suede', ['Dark brown suede'], None, 'no_match'),
    ('White leather', ['Off-white leather'], None, 'no_match'),
    ('Unlined brown cow suede', ['Lined brown cow suede'], None, 'no_match'),
    ('Black leather', ['Black pleather'], None, 'no_match'),
    ('Tan', ['Tan Felt'], None, 'no_match'),
    ('Black leather', ['Black PU leather'], None, 'no_match'),
    ('Brown suede', ['Brown suede lace'], None, 'no_match'),
    ('Polyester foam 5mm', ['Polyether foam 5mm'], None, 'no_match'),
    ('Painted tan canvas', ['Printed tan canvas'], None, 'no_match'),
    ('Brown linen fabric', ['Brown lined fabric'], None, 'no_match'),
    ('HX-11', ['HX-11 brass eyelet'], 'HX-11 brass eyelet', 'exact'),
    # Number formats.
    ('.5 mm grey felt', ['5 mm grey felt', '0.5 mm grey felt'], '0.5 mm grey felt', 'fuzzy'),
    ('100% wool felt', ['100 % wool felt'], '100 % wool felt', 'fuzzy'),
    ('1.50 mm brown suede', ['1.5 mm brown suede'], '1.5 mm brown suede', 'fuzzy'),
    ('Brown suede 1.2-1.4 mm', ['Brown suede, 1.2 mm - 1.4 mm'], 'Brown suede, 1.2 mm - 1.4 mm', 'fuzzy'),
    ('Black TPR sheet 4mm', ['Black TPR sheet, 4 mm', 'Black TPR Sheet 4 mm'], 'Black TPR sheet, 4 mm', 'fuzzy'),
    # Matches that worked before, or were documented.
    ('Brown Suede', ['W9001 Brown Cow Suede'], 'W9001 Brown Cow Suede', 'fuzzy'),
    ('Tan Microfibre', ['Tan Microfiber'], 'Tan Microfiber', 'fuzzy'),
    ('w9001 suede', ['W9001 Brown Cow Suede'], 'W9001 Brown Cow Suede', 'exact'),
    ('VP-052', ['VP-052 Natural covered'], 'VP-052 Natural covered', 'exact'),
    ('brown suede', ['Upper: Brown Suede'], 'Brown Suede', 'exact'),
    ('Felt 5 mm', ['Felt 5mm'], 'Felt 5mm', 'fuzzy'),
])
def test_material_matching(raw, bom, expected, method):
    m = processor(bom).standardize_material(raw)
    assert (m.standardized, m.method) == (expected or raw, method)


def test_bom_reads_every_sheet_and_first_row():
    p = processor({'Grid': [['Alpha Felt']], 'Soles': [['CATEGORY', 'SPEC REF'], ['Rubber', 'TX-9 crepe']]})
    assert p.materials == ['Alpha Felt', 'TX-9 crepe']


# --- model-assisted path, with canned replies ------------------------------

def test_model_match_must_exist_in_bom_and_reloading_bom_clears_cache():
    reply = lambda name: {'best_match': name, 'confidence': 0.95, 'reasoning': 'x'}
    p = processor(['Tan Sherpa Pile'], replies=[reply('Tan Invented Fleece')])
    assert p.standardize_material('Tan Fleece').method == 'no_match'
    p.client = StubClient(reply('Tan Sherpa Pile'))
    assert p.standardize_material('Tan Fleece').standardized == 'Tan Sherpa Pile'
    assert p.load_bom(make_book({'M': [['Black Felt']]}))
    assert p.standardize_material('Tan Fleece').method == 'no_match'


def test_model_sees_relevant_bom_entries_beyond_the_first_fifty():
    p = processor([f'Filler item {i}' for i in range(80)] + ['Tan Sherpa Pile'])
    p.standardize_material('Tan Fleece')
    assert 'Tan Sherpa Pile' in p.client.prompts[0]


def test_model_reply_variants_do_not_drop_fields():
    parsed = {'upper': 'Felt', 'Sock Stamp': 'gold foil', 'Mystery': 'cork wrap', 'Other': 'kraft tag',
              'Lining': 'pile matching upper'}
    # The validator drops two fields; QA adds a missing phrase.
    validated = {'Upper': 'Felt', 'Mystery': 'cork wrap', 'Other': 'kraft tag', 'Trim': ['lace', 'cord']}
    ws = only(sample(upper=None, sole=None), replies=[parsed, validated, {'missing': ['heel tab']}, 'Tan'])
    assert ws['L3'].value == 'Tan'
    assert ws['H6'].value == 'Felt'
    assert ws['H8'].value == 'lace; cord'
    assert ws['H9'].value == 'pile Felt'
    assert ws['H11'].value == 'gold foil'
    assert ws['H19'].value == 'Mystery: cork wrap; kraft tag; heel tab'


def test_notes_share_the_merged_notes_cell_with_the_sample_number():
    ws = only(sample(upper='Upper: Felt\nPlease confirm width'))
    assert ws['H6'].value == 'Felt'
    assert ws['B26'].value == 'SO-1; Please confirm width'
    assert ws['H19'].value is None


def test_failed_sample_leaves_no_half_filled_sheet(monkeypatch):
    p = processor()
    real = p.parse_vendor_materials
    def flaky(upper, sole, **kw):
        if 'Boom' in upper:
            raise ValueError('synthetic failure')
        return real(upper, sole, **kw)
    monkeypatch.setattr(p, 'parse_vendor_materials', flaky)
    result = p.process_spec_sheets(make_log(sample(), sample(name='Bad', upper='Boom')), make_template())
    assert result.success and result.samples_processed == 1 and result.total_samples == 2
    assert load_workbook(BytesIO(result.output_file)).sheetnames == ['Alpha']
    assert any("'Bad'" in e for e in result.errors)


# --- cases found in review -------------------------------------------------

def test_lining_column_does_not_disturb_the_upper_column():
    row = dict(upper='W9001 Suede, Rawhide lace', bom=['W9001 Brown Cow Suede'])
    for lining, expected in ((None, None), ('Tan pile', 'Tan pile'),
                             ('Shaft: Tan pile\nFoot: Shearling', 'Shaft: Tan pile; Foot: Shearling')):
        ws = only(sample(upper=row['upper'], lining=lining), bom=row['bom'])
        assert (ws['H6'].value, ws['H9'].value, ws['H19'].value) == (
            'W9001 Brown Cow Suede', expected, 'Upper material: Rawhide lace')
    ws = only(sample(upper='Upper: Suede\nLining: Tan pile', lining='Tan pile'))
    assert ws['H9'].value == 'Tan pile'


def test_lining_column_is_parsed_on_its_own():
    ws = only(sample(upper='Body: Brown suede\nCollar: Tan knit', lining='Upper: Tan pile\nSock: Shearling'))
    assert (ws['H6'].value, ws['H9'].value, ws['H10'].value) == (
        'Body: Brown suede; Collar: Tan knit', 'Upper: Tan pile', 'Shearling')
    ws = only(sample(lining='Please advise'))
    assert ws['B26'].value == 'SO-1; Lining: Please advise'
    p = processor()
    p.process_spec_sheets(make_log(sample(lining='Tan pile')), make_template())
    assert 'Lining materials: Tan pile' in p.client.prompts[0]


@pytest.mark.parametrize('upper,sole,bom,expected', [
    ('Upper: MB2\nColor: black', None, 'MB2 color tan', {'H6': 'MB2; Color: black'}),
    ('MB2, black', None, 'MB2 color tan', {'H6': 'MB2', 'H19': 'Upper material: black'}),
    (None, 'Black TPR, 4mm', 'Black TPR 6mm', {'H14': 'Black TPR', 'H19': 'Sole material: 4mm'}),
    ('Upper: W9001 suede; 1.2mm', None, 'W9001 suede 1.4mm', {'H6': 'W9001 suede; 1.2mm'}),
    ('Upper: MB2\nBrown suede overlay', 'EVA22, 10mm heel', ['MB2 color tan', 'EVA22 5mm grey EVA'],
     {'H6': 'MB2 color tan; Brown suede overlay', 'H14': 'EVA22 5mm grey EVA', 'H19': 'Sole material: 10mm heel'}),
    ('Upper: MB2\nColor: tan', None, 'MB2 color tan', {'H6': 'MB2 color tan; Color: tan'}),
])
def test_match_may_not_contradict_the_rest_of_the_cell(upper, sole, bom, expected):
    ws = only(sample(upper=upper, sole=sole), bom=[bom] if isinstance(bom, str) else bom)
    assert {ref: ws[ref].value for ref in expected} == expected


def test_requests_name_their_component():
    ws = only(sample(upper='Upper: Felt\nLining: please advise'))
    assert ws['B26'].value == 'SO-1; Lining: please advise'


def test_validator_cannot_drop_or_shorten_values():
    p = processor(replies=[{'Upper': 'Tan Suede'}])
    draft = {'Upper': 'Tan Suede, 1.2mm', 'Lining': 'Tan Suede'}
    assert p.validate_materials('', '', draft) == draft
    p.client = StubClient({'Upper': 'Felt', 'Hardware': 'Brass ring'})
    assert p.validate_materials('', '', {'Upper': 'Felt', 'Other': 'Ring: Brass ring'}) == {
        'Upper': 'Felt', 'Hardware': 'Brass ring'}
    for draft, reply, expected in [
        ({'Upper': 'Black suede', 'Other': 'Tongue: black nylon'},
         *[{'Upper': 'Black suede; Tongue: black nylon'}] * 2),
        ({'Upper': 'Tan Suede 1.2mm', 'Lining': 'Tan Felt 1.2mm'},
         {'Upper': 'Tan Suede 1.2mm', 'Lining': 'Tan Felt'}, None),
        ({'Upper': 'Brown Suede', 'Other': 'Heel tab: Brown Suede'}, {'Upper': 'Brown Suede', 'Other': ''}, None),
        ({'Upper': 'Brown Suede, Tan Pile lining', 'Outsole': 'EVA midsole, TPR'},
         *[{'Upper': 'Brown Suede', 'Lining': 'Tan Pile', 'Midsole': 'EVA', 'Outsole': 'TPR'}] * 2),
    ]:
        p.client = StubClient(reply)
        assert p.validate_materials('', '', draft) == (expected or draft)


@pytest.mark.parametrize('upper,color', [
    ('Upper: MB2', 'Tan'), ('Upper: Gold brushed grey suede', 'Grey'), ('Upper: Suede', 'Natural')])
def test_offline_color_comes_from_the_upper(upper, color):
    assert only(sample(upper=upper, lining='Cream pile'), bom=['MB2 color tan'])['L3'].value == color


def test_long_cells_parse_quickly():
    start = time.perf_counter()
    for text in ('Upper: ' + 'brown suede ' * 2700, 'lining, ' * 4000, 'a ' * 16000, ' ' * 32000, 'x\n' * 16000):
        processor()._regex_parse_materials(text, '')
    assert time.perf_counter() - start < 20


@pytest.mark.parametrize('upper,sole', [('Upper Material', 'Sole (Ref# only)'), ('Uppers', 'Outsole')])
def test_near_miss_material_headers(upper, sole):
    ws = only({'Sample Name': 'A', upper: 'Tan felt', sole: 'TPR'}, headers=['Sample Name', upper, sole])
    assert (ws['H6'].value, ws['H14'].value) == ('Tan felt', 'TPR')


def test_missing_material_column_is_reported():
    result, _ = run({'Sample Name': 'A', 'Upper': 'Felt'}, headers=['Sample Name', 'Upper'])
    assert any("'Sole'" in e for e in result.errors)


def test_date_and_quantity_columns_are_not_identifiers():
    headers = ['Sample Name', 'Sample Order Date', 'Sample Order Qty', 'Sample Order No.',
               'Factory Ref Date', 'Factory Ref #', 'Upper', 'Sole']
    row = dict(zip(headers, ['A', datetime(2026, 5, 1), 2, 'SO-1', datetime(2026, 5, 2), 'FR-1', 'Felt', 'TPR']))
    ws = only(row, headers=headers)
    assert (ws['B26'].value, ws['B5'].value) == ('SO-1', 'FR-1')
    ws = only({**row, 'Sample Order No.': None}, headers=headers)
    assert ws['B26'].value is None


def test_cover_sheet_and_late_header():
    rows = [['Title'], [], ['Season F26'], HEADERS, [sample().get(h) for h in HEADERS]]
    result = processor().process_spec_sheets(make_book({'Cover': [['Dev log'], ['v2']], 'Log': rows}), make_template())
    assert result.success and not result.errors
    assert load_workbook(BytesIO(result.output_file)).sheetnames == ['Alpha']
    result = processor().process_spec_sheets(make_book({'Cover': [['Dev log'], ['v2'], ['x']]}), make_template())
    assert not result.success and 'Sample Name' in result.errors[0]


def test_match_counters_and_whole_number_floats():
    result, wb = run(sample(order=12345.0, upper='Upper: Tan Felt\nTrim: Tan Microfibre\nHardware: ring', sole=None),
                     bom=['Tan Felt', 'Tan Microfiber'])
    assert result.matches_by_method == {'exact_matches': 1, 'fuzzy_matches': 1, 'ai_matches': 0, 'no_matches': 1}
    assert cell_text(12345.0) == wb.worksheets[0]['B26'].value == '12345'


def test_matching_upper_is_substituted_literally():
    ws = only(sample(upper='Upper: Felt \\1\\d\nLining: matching upper'))
    assert ws['H9'].value == 'Felt \\1\\d'


def test_all_samples_failing_is_a_failure(monkeypatch):
    p = processor()
    def boom(*a, **k):
        raise ValueError('synthetic failure')
    monkeypatch.setattr(p, 'parse_vendor_materials', boom)
    result = p.process_spec_sheets(make_log(sample()), make_template())
    assert not result.success and result.output_file is None and "'Alpha'" in result.errors[0]


def test_generated_labelled_cells_lose_nothing():
    labels = ['Upper', 'Lining', 'Trim', 'Hardware', 'Midsole', 'Outsole', 'Swing tag', 'Heel tab', 'Sock label']
    for seed in range(200):
        rng = random.Random(seed)
        picked = rng.sample(labels, rng.randint(1, len(labels)))
        words = {label: f'mat{i}x{seed}' for i, label in enumerate(picked)}
        cell = '\n'.join(f'{label}: {word}, {i + 1}mm' for i, (label, word) in enumerate(words.items()))
        parsed = processor()._regex_parse_materials(cell, '')
        for i, (label, word) in enumerate(words.items()):
            holders = [k for k, v in parsed.items() if f'{word}, {i + 1}mm' in v]
            fallback = 'Other' if any(w in CATEGORY_KEYS for w in picked) else 'Upper'
            assert holders == [label if label in CATEGORY_KEYS else
                               'Sock Label' if label == 'Sock label' else
                               'Other' if 'Sock label' in picked else fallback], (cell, parsed)


# --- completeness check on model output ------------------------------------

COMPLETE_CELL = 'Upper: Tan Suede, 1.2mm\nTrim: lace\nHeel tab: black TPU'


@pytest.mark.parametrize('reply,cells,warned', [
    # Omitted by the model, and unnoticed by its validation and QA passes.
    ({'Upper': 'Tan Suede'},
     {'H6': 'Tan Suede', 'H8': 'lace', 'H9': 'Tan Suede', 'H14': 'TPR',
      'H19': 'Upper: 1.2mm; Heel tab: black TPU'}, True),
    # Complete, though refiled, respelled or reformatted: left exactly as the model gave it.
    ({'Upper': 'Tan Suede 1.2 mm', 'Lining': 'Tan Suede', 'Hardware': 'lace', 'Outsole': 'TPR',
      'Trim': 'Heel tab - black TPU'},
     {'H6': 'Tan Suede 1.2 mm', 'H8': 'Heel tab - black TPU', 'H18': 'lace', 'H19': None}, False),
])
def test_text_the_model_omits_is_restored_and_reported(reply, cells, warned):
    result, wb = run(sample(upper=COMPLETE_CELL, lining='Tan Suede', sole='TPR'),
                     replies=[reply, reply, {'missing': []}, 'Tan'])
    ws = wb.worksheets[0]
    assert {ref: ws[ref].value for ref in cells} == cells
    assert bool([e for e in result.errors if "'Alpha'" in e and 'left out' in e]) == warned


def test_completeness_check_never_fires_on_the_offline_parser():
    parts = ['Upper: Brown Suede, 1.2 mm', 'Tan felt', 'Lining: please advise', 'Ball stitching: ecru',
             'Stitching:', 'Vamp: M63-360', 'Heel tab:', 'Color: Tan', 'Trim: lace; cord', 'Lining + Sock: Pile',
             'Outsole material: TPR 4mm', '- Hardware (eyelet): brass', 'Upper: Brown Suede, 1.2 mm']
    for seed in range(150):
        rng = random.Random(seed)
        texts = ['\n'.join(rng.sample(parts, rng.randint(0, 5))) for _ in range(3)]
        p = processor()
        parsed = p._post_process_materials(p._regex_parse_materials(*texts))
        assert p._restore_missing(parsed, *texts) == (parsed, []), texts


@pytest.mark.parametrize('upper,reply,restored', [
    # Changed codes and sizes are not spelling variants.
    ('Upper: W1063 Brown Suede', {'Upper': 'W1036 Brown Suede'}, ['Upper: W1063 Brown Suede']),
    ('Upper: W1063 Brown Suede', {'Upper': 'W106 Brown Suede'}, ['Upper: W1063 Brown Suede']),
    ('Midsole: 10mm EVA', {'Midsole': '1mm EVA'}, ['Midsole: 10mm EVA']),
    # The lost words also occur in another component.
    ('Upper: Black Suede\nLining: Black Pile', {'Upper': 'Black Suede', 'Lining': 'Pile'}, ['Lining: Black Pile']),
    ('Upper: Tan Suede\nCollar: Black Leather\nHeel tab: Tan Leather',
     {'Upper': 'Tan Suede', 'Trim': 'Collar: Black Leather'}, ['Heel tab: Tan Leather']),
    # Complete replies, reworded or merged.
    ('Upper: Tan Suede w/ whipstitch', {'Upper': 'Tan Suede with whipstitch'}, []),
    ('Outsole: Anti-slip TPR', {'Outsole': 'Antislip TPR'}, []),
    ('Outsole: Antislip TPR', {'Outsole': 'Anti-slip TPR'}, []),
    ('Insole: 1/4" foam', {'Insole': '1/4 inch foam'}, []),
    ('Please advise on toe shape', {'Notes': 'Advise toe shape'}, []),
    ('Upper: Tan Suede\nTrim: Tan binding', {'Upper': 'Tan Suede with Tan binding'}, []),
    ('Upper: Felt\nHardware: N/A\nTrim: none', {'Upper': 'Felt'}, []),
])
def test_completeness_check_precision(upper, reply, restored):
    assert processor()._restore_missing(reply, upper, '')[1] == restored

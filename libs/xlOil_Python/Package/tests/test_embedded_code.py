"""Workbook modules carried inside the workbook file (xloil.embedded_code), stub mode: reading, the SHA-256 check,
unpacking, trust, the module beside the workbook winning, and the WorkbookOpen hook importing the module linked to
its workbook on the add-in's loader thread."""
import base64
import hashlib
import io
import os
import sys
import zipfile

import pytest

import xloil  # noqa: F401  (stub mode: sets up xloil_core)
import xloil_core
from xloil import embedded_code as ec


def make_zip(files):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, 'w') as z:
        for name, text in files.items():
            z.writestr(name, text)
    return buf.getvalue()


def make_workbook(path, data, ns='urn:xloil:embedded-python', root='xloil', sha=None):
    """A minimal package with the code part (the reader looks only at customXml parts)."""
    sha = sha or hashlib.sha256(data).hexdigest()
    b64 = base64.b64encode(data).decode()
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('[Content_Types].xml', '<Types/>')
        z.writestr('xl/workbook.xml', '<workbook/>')
        z.writestr('customXml/item1.xml', f'<?xml version="1.0"?><{root} xmlns="{ns}" sha256="{sha}" files="2" '
                                          f'built="2026-12-07"><zip>\n{b64}\n</zip></{root}>')
        z.writestr('customXml/itemProps1.xml', '<ds:datastoreItem/>')
    return str(path)


CODE = {'workbook_module.py': 'import helper\nVALUE = helper.X\n', 'python_code/helper.py': 'X = 42\n'}


@pytest.fixture(autouse=True)
def home(tmp_path, monkeypatch):
    monkeypatch.setenv('XLOIL_EMBEDDED_HOME', str(tmp_path / 'home'))
    monkeypatch.delenv('XLOIL_EMBEDDED_TRUST_ALL', raising=False)
    monkeypatch.delenv('XLOIL_EMBEDDED_CODE', raising=False)
    ec._loaded.clear()
    path0 = list(sys.path)
    yield
    sys.path[:] = path0


def test_read_unpack_and_link(tmp_path):
    wb = make_workbook(tmp_path / 'Book.xlsx', make_zip(CODE))
    attrs, data = ec.read(wb)
    assert attrs['files'] == '2'
    mod = ec.prepare(wb, str(tmp_path / 'Book.py'), confirm=lambda *a: True)
    assert os.path.basename(mod) == 'Book.py'
    code = os.path.dirname(os.path.dirname(os.path.dirname(mod)))
    assert os.path.join(code, 'python_code') in sys.path
    assert open(mod).read() == CODE['workbook_module.py']
    assert ec.unpack(attrs, data) == code                      # once per version
    assert ec.trusted(attrs['sha256'])


def test_earlier_calcbook_namespace_is_read(tmp_path):
    wb = make_workbook(tmp_path / 'Old.xlsx', make_zip(CODE), ns='urn:calcbook:python-code', root='calcbook')
    assert ec.read(wb)[0]['files'] == '2'


def test_damaged_and_untrusted_code_is_not_run(tmp_path):
    bad = make_workbook(tmp_path / 'Bad.xlsx', make_zip(CODE), sha='0' * 64)
    with pytest.raises(ValueError, match='damaged'):
        ec.read(bad)
    wb = make_workbook(tmp_path / 'Book.xlsx', make_zip(CODE))
    assert ec.prepare(wb, str(tmp_path / 'Book.py'), confirm=lambda *a: False) is None
    assert not ec.trusted(ec.read(wb)[0]['sha256'])


def test_bad_paths_are_refused(tmp_path):
    data = make_zip({'workbook_module.py': '', '../evil.py': ''})
    wb = make_workbook(tmp_path / 'Book.xlsx', data)
    with pytest.raises(ValueError, match='bad path'):
        ec.prepare(wb, None, confirm=lambda *a: True)


def test_module_beside_the_workbook_wins(tmp_path):
    wb = make_workbook(tmp_path / 'Book.xlsx', make_zip(CODE))
    (tmp_path / 'Book.py').write_text('')
    assert ec.prepare(wb, str(tmp_path / 'Book.py'), confirm=lambda *a: pytest.fail('asked')) is None
    assert ec._beside(wb, '*.py') == str(tmp_path / 'Book.py')
    assert ec._beside(wb, '*_mod.py') == str(tmp_path / 'Book_mod.py')


def test_workbook_open_hook(tmp_path, monkeypatch):
    wb = make_workbook(tmp_path / 'Book.xlsx', make_zip(CODE))
    monkeypatch.setenv('XLOIL_EMBEDDED_TRUST_ALL', '1')

    class Event(list):
        def __iadd__(self, fn):
            self.append(fn)
            return self

    class Loop:
        def call_soon_threadsafe(self, fn, *args):
            fn(*args)

    class Addin:
        pathname = str(tmp_path / 'xlOil.xll')
        settings = {'xlOil_Python': {'WorkbookModule': '*.py'}}
        event_loop = Loop()

    imported = []
    monkeypatch.setattr(xloil_core.event, 'WorkbookOpen', Event(), raising=False)
    monkeypatch.setattr(ec, '_installed', [])
    import xloil.importer as imp
    monkeypatch.setattr(imp, '_import_file_and_scan', lambda p, a, w: imported.append((p, w)))
    assert ec.install(Addin())
    assert not ec.install(Addin())                             # once
    xloil_core.event.WorkbookOpen[0](str(tmp_path), 'Book.xlsx')
    assert len(imported) == 1
    mod, linked = imported[0]
    assert linked == os.path.join(str(tmp_path), 'Book.xlsx') and os.path.basename(mod) == 'Book.py'
    ec._loaded.clear()
    monkeypatch.setenv('XLOIL_EMBEDDED_CODE', '0')
    monkeypatch.setattr(ec, '_installed', [])
    assert not ec.install(Addin())                             # turned off

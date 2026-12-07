"""
Workbook modules carried inside the workbook file.

A workbook module is normally a file ``<workbook name>.py`` beside the workbook (the ``WorkbookModule`` setting). This
module lets the module, and the Python package folder it needs, travel inside the ``.xlsx`` itself, so the workbook
can be sent alone. xlOil handles it when the workbook opens:

1. ``<workbook name>.py`` beside the workbook: xlOil's usual loading applies; nothing is done here.
2. The workbook carries no code: nothing to do.
3. The code's SHA-256 is not yet trusted on this PC: a Yes / No box asks once (opening such a workbook runs its code,
   like a macro). Yes is remembered for that version of the code in ``%LOCALAPPDATA%\\xlOil\\embedded\\trusted.txt``.
4. The code is unpacked once per version to ``%LOCALAPPDATA%\\xlOil\\embedded\\code\\<sha12>\\`` (temp folder, then
   one rename), its ``python_code`` folder goes on ``sys.path``, and the module is imported as the workbook's module
   (linked to the workbook, like ``<name>.py``), on the add-in's loader thread.

Format: one custom XML part of the package (Excel keeps custom XML parts when it saves)::

    <xloil xmlns="urn:xloil:embedded-python" sha256="..." files="..." built="..."><zip>BASE64</zip></xloil>

The zip holds ``workbook_module.py`` and, optionally, ``python_code/...``. Its SHA-256 is checked before use. The
calcbook workbooks' earlier namespace ``urn:calcbook:python-code`` (root element ``calcbook``) is read too.

Settings: ``EmbeddedCode=false`` in the ``[xlOil_Python]`` section of xlOil.ini, or the environment variable
``XLOIL_EMBEDDED_CODE=0``, turns this off. ``XLOIL_EMBEDDED_TRUST_ALL=1`` skips the question (tests, managed PCs).
"""
import base64
import hashlib
import io
import ntpath
import os
import re
import shutil
import sys
import tempfile
import zipfile

NAMESPACES = ('urn:xloil:embedded-python', 'urn:calcbook:python-code')
CODE_DIR = 'python_code'
MODULE = 'workbook_module.py'
_ROOT = re.compile(r'<(?:\w+:)?(xloil|calcbook)\b[^>]*>', re.S)
_ATTR = re.compile(r'(\w+)="([^"]*)"')
_loaded = {}                                     # workbook path (normcase) -> module file
_installed = []


def home():
    """Per-user folder for unpacked code and the trust list."""
    base = os.environ.get('XLOIL_EMBEDDED_HOME') or os.path.join(
        os.environ.get('LOCALAPPDATA') or os.path.join(os.path.expanduser('~'), '.local', 'share'), 'xlOil', 'embedded')
    os.makedirs(base, exist_ok=True)
    return base


# ------------------------------------------------------------------------------------------------ reading
def find_part(z):
    """Name of the custom XML part holding embedded code in an open package (zipfile), or None."""
    for n in z.namelist():
        if n.startswith('customXml/item') and n.endswith('.xml') and 'Props' not in n:
            with z.open(n) as fh:
                head = fh.read(400)
            if any(ns.encode() in head for ns in NAMESPACES):
                return n
    return None


def parse(xml):
    """(attributes, zip bytes) from the part's text; raises ValueError when the SHA-256 differs."""
    m = _ROOT.search(xml)
    if not m:
        raise ValueError('no embedded code element')
    attrs = dict(_ATTR.findall(m.group(0)))
    a = xml.index('<zip>', m.end()) + 5
    b = xml.index('</zip>', a)
    data = base64.b64decode(''.join(xml[a:b].split()))
    if hashlib.sha256(data).hexdigest() != attrs.get('sha256'):
        raise ValueError('embedded code damaged (SHA-256 differs)')
    return attrs, data


def read(path):
    """(attributes, zip bytes) of the code a workbook file carries, or None."""
    try:
        z = zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        return None
    with z:
        part = find_part(z)
        return parse(z.read(part).decode('utf-8')) if part else None


def unpack(attrs, data, base=None):
    """Folder holding this version's code, unpacked once (temp folder, then one rename)."""
    dest = os.path.join(base or os.path.join(home(), 'code'), attrs['sha256'][:12])
    if os.path.isfile(os.path.join(dest, MODULE)):
        return dest
    os.makedirs(os.path.dirname(dest), exist_ok=True)
    tmp = tempfile.mkdtemp(prefix='.unpack_', dir=os.path.dirname(dest))
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for n in z.namelist():
                if n.startswith(('/', '\\')) or ':' in n or '..' in n.replace('\\', '/').split('/'):
                    raise ValueError('bad path in the embedded code: ' + n)
            if MODULE not in z.namelist():
                raise ValueError('the embedded code has no ' + MODULE)
            z.extractall(tmp)
        try:
            os.rename(tmp, dest)
        except OSError:                          # another Excel unpacked the same version meanwhile
            if not os.path.isfile(os.path.join(dest, MODULE)):
                raise
    finally:
        if os.path.isdir(tmp):
            shutil.rmtree(tmp, ignore_errors=True)
    return dest


def module_copy(code, workbook):
    """The module file for one workbook: named like the workbook, one folder per workbook path (the module is linked
    to its workbook by file path, so two workbooks with the same code each need their own file)."""
    stem = os.path.splitext(ntpath.basename(workbook))[0]
    key = hashlib.sha1(os.path.normcase(workbook).encode('utf-8')).hexdigest()[:10]
    d = os.path.join(code, 'books', key)
    os.makedirs(d, exist_ok=True)
    out = os.path.join(d, stem + '.py')
    src = os.path.join(code, MODULE)
    if not os.path.isfile(out) or open(out, 'rb').read() != open(src, 'rb').read():
        shutil.copyfile(src, out)
    return out


# ------------------------------------------------------------------------------------------------ trust
def _trust_file():
    return os.path.join(home(), 'trusted.txt')


def trusted(sha):
    if os.environ.get('XLOIL_EMBEDDED_TRUST_ALL', '') not in ('', '0'):
        return True
    try:
        with open(_trust_file(), encoding='utf-8') as fh:
            return any(line.split()[:1] == [sha] for line in fh)
    except OSError:
        return False


def trust(sha, note=''):
    with open(_trust_file(), 'a', encoding='utf-8') as fh:
        fh.write((f'{sha} {note}'.rstrip()) + '\n')


def ask(workbook, attrs):
    """Yes / No message box (Windows); False elsewhere."""
    try:
        import ctypes
        user32 = ctypes.windll.user32
    except (ImportError, AttributeError):
        return False
    msg = (f'{ntpath.basename(workbook)} contains Python code ({attrs.get("files", "?")} files, built '
           f'{attrs.get("built", "?")}, code {attrs.get("sha256", "")[:12]}).\n\n'
           'Run it? Answer Yes only for a workbook from a source you trust: the code runs with your rights, like a '
           'macro. Yes is remembered for this version of the code.')
    MB_YESNO, MB_ICONQUESTION, MB_SETFOREGROUND, MB_TOPMOST, IDYES = 0x4, 0x20, 0x10000, 0x40000, 6
    return user32.MessageBoxW(0, msg, 'xlOil: workbook Python code',
                              MB_YESNO | MB_ICONQUESTION | MB_SETFOREGROUND | MB_TOPMOST) == IDYES


# ------------------------------------------------------------------------------------------------ loading
def prepare(workbook, beside, confirm=ask, log=None):
    """Steps 1-4 up to the import: the module file to import for the workbook, or None (reason in the log).
    beside: the path of the usual workbook module (``<name>.py`` beside the workbook)."""
    log = log or (lambda m: None)
    key = os.path.normcase(workbook)
    if key in _loaded:
        return _loaded[key]
    if beside and os.path.isfile(beside):
        return None
    got = read(workbook)
    if not got:
        return None
    attrs, data = got
    if not trusted(attrs['sha256']):
        if not confirm(workbook, attrs):
            log(f'{ntpath.basename(workbook)}: embedded Python code not run (not trusted)')
            return None
        trust(attrs['sha256'], ntpath.basename(workbook))
    code = unpack(attrs, data)
    lib = os.path.join(code, CODE_DIR)
    if os.path.isdir(lib) and lib not in sys.path:
        sys.path.insert(0, lib)
    mod = module_copy(code, workbook)
    _loaded[key] = mod
    log(f'{ntpath.basename(workbook)}: embedded Python code {attrs["sha256"][:12]} from {code}')
    return mod


def _enabled(addin):
    if os.environ.get('XLOIL_EMBEDDED_CODE', '') in ('0', 'false', 'False'):
        return False
    from .importer import _addin_setting
    v = _addin_setting(addin, 'EmbeddedCode', True)
    return v not in (False, 'false', 'False', 0, '0')


def _beside(workbook, pattern='*.py'):
    """The usual workbook module's path: the WorkbookModule pattern with '*' = the workbook path without extension."""
    pattern = pattern if isinstance(pattern, str) and '*' in pattern else '*.py'
    return pattern.replace('*', os.path.splitext(workbook)[0], 1)


def install(addin):
    """Called once when xlOil starts (core add-in): load embedded workbook modules from now on, and for workbooks
    already open."""
    if _installed or not _enabled(addin):
        return False
    import xloil_core
    from .logging import log
    from .importer import _import_file_and_scan, _addin_setting
    pattern = _addin_setting(addin, 'WorkbookModule', '*.py')

    def load(path, name):
        try:
            wb = path if (name is None or not path or ntpath.basename(path) == name) else os.path.join(path, name)
            if wb.lower().startswith('http'):             # SharePoint / OneDrive URLs: no local file to read
                return
            mod = prepare(wb, _beside(wb, pattern), log=log.info)
            if mod:
                _import_file_and_scan(mod, addin, wb)
        except Exception as e:  # noqa: BLE001  (never stop Excel opening a workbook)
            log.warn("Embedded Python code of '%s' not loaded: %s", name or path, e)

    def on_open(path, name):
        addin.event_loop.call_soon_threadsafe(load, path, name)   # the loader thread, as for <name>.py

    xloil_core.event.WorkbookOpen += on_open
    _installed.append(on_open)
    try:
        from . import workbooks
        for wb in workbooks:
            on_open(wb.path, wb.name)
    except Exception:  # noqa: BLE001
        pass
    return True

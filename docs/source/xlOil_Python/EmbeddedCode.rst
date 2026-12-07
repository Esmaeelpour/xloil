=====================================
Workbook modules inside the workbook
=====================================

A workbook module is normally ``<workbook name>.py`` beside the workbook (the ``WorkbookModule`` setting). Since
0.22.1.post30 the module, and a folder of Python packages it needs, can travel inside the ``.xlsx`` itself, so the
workbook can be sent as one file. The PC needs Python and xlOil (and whatever the code imports from site-packages),
nothing else.

When a workbook opens (``xloil.embedded_code``, enabled for the core add-in at start-up):

1. ``<workbook name>.py`` beside the workbook: the usual loading applies and the embedded code is ignored.
2. Otherwise, if the workbook carries code whose SHA-256 is not yet trusted on this PC, a Yes / No box asks once.
   Opening such a workbook runs its code with the user's rights, like a macro. Yes is remembered for that version of
   the code in ``%LOCALAPPDATA%\xlOil\embedded\trusted.txt``.
3. The code is unpacked once per version to ``%LOCALAPPDATA%\xlOil\embedded\code\<sha12>\``, its
   ``python_code`` folder is put on ``sys.path``, and the module is imported as the workbook's module (linked to
   the workbook, as ``<name>.py`` would be), on the loader thread.

Format
------

One custom XML part of the package (Excel keeps custom XML parts when it saves the workbook), referenced from
``xl/_rels/workbook.xml.rels`` with its ``itemProps`` part::

    <xloil xmlns="urn:xloil:embedded-python" sha256="<sha256 of the zip>" files="66" built="2026-12-07">
      <zip>BASE64 of a zip</zip>
    </xloil>

The zip holds ``workbook_module.py`` (the module) and optionally ``python_code/...`` (packages it imports). The
SHA-256 is checked before anything is unpacked; paths with ``..`` are refused. Tools that re-save the workbook with
openpyxl drop custom XML parts and must put the part back.

Settings
--------

* ``EmbeddedCode=false`` in the ``[xlOil_Python]`` section of ``xlOil.ini``, or ``XLOIL_EMBEDDED_CODE=0``: off.
* ``XLOIL_EMBEDDED_TRUST_ALL=1``: no question (tests, managed PCs).
* ``XLOIL_EMBEDDED_HOME``: another folder for the unpacked code and the trust list.

Delete ``%LOCALAPPDATA%\xlOil\embedded`` to forget every trusted version and unpacked copy.

"""Repack the Strict Orders fixture with one forced ZIP64 member."""
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

HERE = Path(__file__).parent


class Stream(BytesIO):
    """Model a writer that cannot seek back to patch each file header."""

    def seek(self, *args):
        raise OSError("Unseekable stream")


for mode, output in [("seek", BytesIO()), ("stream", Stream())]:
    with ZipFile(HERE.parent / "dialect-strict.xlsx") as source:
        with ZipFile(output, "w") as archive:
            for name in source.namelist():
                entry = ZipInfo(name, (2000, 1, 1, 0, 0, 0))
                entry.compress_type = ZIP_DEFLATED
                force = name == "xl/worksheets/sheet1.xml"
                with archive.open(entry, "w", force_zip64=force) as body:
                    body.write(source.read(name))
    (HERE / f"python-{mode}.xlsx").write_bytes(output.getvalue())

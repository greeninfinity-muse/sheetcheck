"""Recalculate an .xlsx workbook with LibreOffice headless.

Two things force a genuine recalculation rather than trusting the cached
values stored in the file:

1. LibreOffice runs with a throwaway user profile whose
   ``OOXMLRecalcMode`` is set to 0 ("always recalculate").
2. The input copy is rewritten before conversion: ``calcChain.xml`` is
   removed and ``fullCalcOnLoad="1"`` is set on ``calcPr`` in
   ``workbook.xml``. Without this, LibreOffice trusts the cached results
   of any file that carries them (which is every file Excel or
   LibreOffice itself wrote) and returns the stale values untouched —
   which silently defeats the cross-check.
"""

from __future__ import annotations

import re
import shutil
import subprocess
import zipfile
from pathlib import Path

PROFILE_XCU = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
 <item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""

_CALC_CHAIN_PART = "xl/calcChain.xml"
_CALC_CHAIN_CONTENT_TYPE = (
    "/xl/calcChain.xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml",
)


class RecalcError(RuntimeError):
    """Raised when LibreOffice cannot recalculate the workbook."""


def _force_full_recalc(src: Path, dest: Path) -> None:
    """Copy *src* to *dest*, flagging it for a full recalculation on load.

    Drops the cached calculation chain and sets ``fullCalcOnLoad`` so
    the next application to open the file recomputes every formula
    instead of trusting stored results.
    """
    with zipfile.ZipFile(src) as zin:
        names = zin.namelist()
        entries = {name: zin.read(name) for name in names}

    entries.pop(_CALC_CHAIN_PART, None)

    content_types = entries.get("[Content_Types].xml")
    if content_types is not None:
        text = content_types.decode("utf-8")
        part, ctype = _CALC_CHAIN_CONTENT_TYPE
        text = re.sub(
            r'<Override PartName="' + re.escape(part) + r'" '
            r'ContentType="' + re.escape(ctype) + r'"\s*/>',
            "",
            text,
        )
        entries["[Content_Types].xml"] = text.encode("utf-8")

    workbook_xml = entries.get("xl/workbook.xml")
    if workbook_xml is not None:
        text = workbook_xml.decode("utf-8")
        if "<calcPr" in text:
            if "fullCalcOnLoad" not in text:
                text = re.sub(
                    r"<calcPr([^>]*?)/>",
                    r'<calcPr\1 fullCalcOnLoad="1"/>',
                    text,
                    count=1,
                )
        else:
            text = text.replace(
                "</workbook>",
                '<calcPr fullCalcOnLoad="1"/></workbook>',
                1,
            )
        entries["xl/workbook.xml"] = text.encode("utf-8")

    with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)


def recalculate(
    src: Path,
    workdir: Path,
    soffice: str = "soffice",
    timeout: int = 120,
) -> Path:
    """Recalculate *src* and return the path of the recalculated copy.

    *workdir* must exist and is used for the LibreOffice profile and
    output. The returned file has the same name as *src*.
    """
    soffice_bin = shutil.which(soffice)
    if soffice_bin is None:
        raise RecalcError(
            f"LibreOffice not found: no executable named {soffice!r} on PATH. "
            "Install LibreOffice to use sheetcheck."
        )

    profile_dir = workdir / "lo-profile"
    user_dir = profile_dir / "user"
    user_dir.mkdir(parents=True, exist_ok=True)
    (user_dir / "registrymodifications.xcu").write_text(
        PROFILE_XCU, encoding="utf-8"
    )
    outdir = workdir / "out"
    outdir.mkdir(parents=True, exist_ok=True)

    # Recalculate a rewritten copy, so the original file is never touched
    # and stale cached values cannot survive the round-trip.
    work_copy = workdir / src.name
    _force_full_recalc(src, work_copy)

    cmd = [
        soffice_bin,
        "--headless",
        "--norestore",
        f"-env:UserInstallation=file://{profile_dir}",
        "--convert-to",
        "xlsx",
        "--outdir",
        str(outdir),
        str(work_copy),
    ]
    try:
        proc = subprocess.run(
            cmd,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            text=True,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired as exc:
        raise RecalcError(
            f"LibreOffice timed out after {timeout}s recalculating {src.name}"
        ) from exc
    except OSError as exc:
        raise RecalcError(f"Could not run LibreOffice: {exc}") from exc

    out_path = outdir / src.name
    if proc.returncode != 0 or not out_path.exists():
        raise RecalcError(
            f"LibreOffice failed to recalculate {src.name} "
            f"(exit {proc.returncode}):\n{proc.stdout.strip()}"
        )
    return out_path

"""Stage regenerated Office reports beside their destinations before replacing them."""

import os
import shutil
import tempfile
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import BadZipFile, ZipFile


def _check_existing_report(path):
    """Identify exports by their stable sheet names or report slide titles and tables."""
    try:
        with ZipFile(path) as archive:
            if path.suffix.lower() == ".xlsx":
                book = ET.fromstring(archive.read("xl/workbook.xml"))
                names = {sheet.get("name") for sheet in book.findall(".//{*}sheet")}
                if {"Overall MP", "Source", "Checks", "Colours"} <= names:
                    return
            else:
                titles = {"land use summary", "land use program & industrial breakdown"}
                for name in archive.namelist():
                    if not re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                        continue
                    slide = ET.fromstring(archive.read(name))
                    cells = {" ".join(cell.itertext()).strip().casefold()
                             for cell in slide.findall(".//{*}tbl/{*}tr/{*}tc")}
                    if not {"area (sqm)", "area (ha)"} <= cells or not {"%", "% of site"} & cells:
                        continue
                    for shape in slide.findall(".//{*}sp"):
                        text = " ".join(node.text or "" for node in shape.findall(".//{*}t"))
                        titles.discard(" ".join(text.casefold().split()))
                    if not titles:
                        return
    except (BadZipFile, ET.ParseError, KeyError):
        pass
    raise ValueError(f"Unrecognized Export Land Use report: {path}\n"
                     "Choose a previous Export Land Use report, or use Generate files to create a new one.")


def _version(path):
    stat = path.stat()
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns


def replace_reports(xlsx, pptx, write):
    """Call write(staged_xlsx, staged_pptx) once, then commit the selected reports."""
    targets = [Path(p).absolute() if p else None for p in (xlsx, pptx)]
    staged = [None, None]
    jobs = []
    folders = []
    committed = []
    keep = set()
    try:
        for i, (target, suffix) in enumerate(zip(targets, (".xlsx", ".pptx"))):
            if target is None:
                continue
            if target.suffix.lower() != suffix or not target.is_file():
                raise ValueError(f"Choose an existing {suffix} report: {target}")
            version = _version(target)
            _check_existing_report(target)
            folder = Path(tempfile.mkdtemp(prefix=".lup-refresh-", dir=target.parent))
            folders.append(folder)
            staged[i] = str(folder / ("updated" + suffix))
            backup = folder / ("original" + suffix)
            shutil.copy2(target, backup)
            jobs.append((target, staged[i], backup, version))
        if not jobs:
            raise ValueError("Choose at least one existing report.")
        write(*staged)
        for target, updated, backup, version in jobs:
            part = "xl/workbook.xml" if target.suffix.lower() == ".xlsx" else "ppt/presentation.xml"
            with ZipFile(updated) as archive:
                if part not in archive.namelist() or archive.testzip() is not None:
                    raise ValueError(f"Generated report failed validation: {target.name}")
        for target, updated, backup, version in jobs:
            if _version(target) != version:
                raise RuntimeError(f"Report changed during generation: {target}")
            os.replace(updated, target)
            committed.append((target, backup))
    except Exception as error:
        for target, backup in reversed(committed):
            try:
                os.replace(backup, target)
            except OSError:
                keep.add(backup.parent)
        if keep:
            paths = ", ".join(str(p) for p in sorted(keep))
            raise RuntimeError(f"{error}\nOriginal report backups for manual recovery: {paths}") from error
        if isinstance(error, PermissionError):
            raise RuntimeError(f"Close the reports in Office and check folder write access.\n{error}") from error
        raise
    finally:
        for folder in folders:
            if folder not in keep:
                shutil.rmtree(folder, ignore_errors=True)

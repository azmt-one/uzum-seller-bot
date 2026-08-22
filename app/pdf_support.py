from __future__ import annotations

import os
import zipfile
from collections.abc import Iterable
from pathlib import Path

_SYSTEM_REGULAR_FONTS = (
    Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
    Path("/usr/share/fonts/dejavu/DejaVuSans.ttf"),
    Path("/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf"),
)
_SYSTEM_BOLD_FONTS = (
    Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
    Path("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf"),
    Path("/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf"),
)


def _existing_file(paths: Iterable[Path | None]) -> Path | None:
    for candidate in paths:
        if candidate is None:
            continue
        try:
            if candidate.is_file() and os.access(candidate, os.R_OK):
                return candidate
        except OSError:
            continue
    return None


def resolve_pdf_font_paths(
    configured: str | Path | None = None,
    *,
    app_dir: str | Path | None = None,
    system_regular_fonts: Iterable[Path] | None = None,
    system_bold_fonts: Iterable[Path] | None = None,
) -> tuple[Path, Path]:
    """Resolve a readable Unicode regular/bold pair without OS assumptions."""

    bundled_dir = Path(__file__).resolve().parent / "fonts"
    base_dir = (
        Path(app_dir)
        if app_dir is not None
        else Path(__file__).resolve().parents[1]
    )
    configured_path = (
        Path(str(configured).strip())
        if str(configured or "").strip()
        else None
    )
    regular = _existing_file(
        (
            configured_path,
            bundled_dir / "DejaVuSans.ttf",
            base_dir / "DejaVuSans.ttf",
            base_dir / "app" / "fonts" / "DejaVuSans.ttf",
            *(
                tuple(system_regular_fonts)
                if system_regular_fonts is not None
                else _SYSTEM_REGULAR_FONTS
            ),
        )
    )
    if regular is None:
        raise RuntimeError(
            "Не найден Unicode-шрифт для PDF. Восстановите app/fonts "
            "или укажите PDF_FONT_PATH."
        )

    configured_bold_candidates: list[Path] = []
    if configured_path is not None:
        configured_bold_candidates.extend(
            [
                configured_path.with_name(
                    f"{configured_path.stem}-Bold{configured_path.suffix}"
                ),
                configured_path.with_name(
                    configured_path.name.replace("Regular", "Bold")
                ),
            ]
        )
    bold = _existing_file(
        (
            *configured_bold_candidates,
            bundled_dir / "DejaVuSans-Bold.ttf",
            base_dir / "DejaVuSans-Bold.ttf",
            base_dir / "app" / "fonts" / "DejaVuSans-Bold.ttf",
            *(
                tuple(system_bold_fonts)
                if system_bold_fonts is not None
                else _SYSTEM_BOLD_FONTS
            ),
            regular,
        )
    )
    return regular, bold or regular


def validate_pdf_file(path: str | Path) -> Path:
    """Reject an empty or truncated file before Telegram receives it."""

    target = Path(path)
    if not target.is_file() or target.stat().st_size < 128:
        raise RuntimeError("PDF-файл не создан или пуст")
    with target.open("rb") as stream:
        if stream.read(5) != b"%PDF-":
            raise RuntimeError("Созданный файл не является PDF")
        stream.seek(max(0, target.stat().st_size - 2048))
        if b"%%EOF" not in stream.read():
            raise RuntimeError("PDF-файл записан не полностью")
    return target


def validate_xlsx_file(path: str | Path) -> Path:
    """Check the ZIP container and required workbook parts before delivery."""

    target = Path(path)
    if not target.is_file() or target.stat().st_size < 256:
        raise RuntimeError("Excel-файл не создан или пуст")
    try:
        with zipfile.ZipFile(target) as archive:
            names = set(archive.namelist())
            required = {"[Content_Types].xml", "xl/workbook.xml"}
            if not required.issubset(names):
                raise RuntimeError("Созданный файл не является книгой Excel")
            broken_member = archive.testzip()
            if broken_member is not None:
                raise RuntimeError(
                    f"Excel-файл повреждён: {Path(broken_member).name}"
                )
    except zipfile.BadZipFile as error:
        raise RuntimeError(
            "Созданный файл не является книгой Excel"
        ) from error
    return target


def validate_docx_file(path: str | Path) -> Path:
    """Check the ZIP container and required Word document parts."""

    target = Path(path)
    if not target.is_file() or target.stat().st_size < 256:
        raise RuntimeError("Word-файл не создан или пуст")
    try:
        with zipfile.ZipFile(target) as archive:
            names = set(archive.namelist())
            required = {
                "[Content_Types].xml",
                "_rels/.rels",
                "word/document.xml",
            }
            if not required.issubset(names):
                raise RuntimeError("Созданный файл не является документом Word")
            document_info = archive.getinfo("word/document.xml")
            if document_info.file_size <= 0:
                raise RuntimeError("Документ Word не содержит основную часть")
            broken_member = archive.testzip()
            if broken_member is not None:
                raise RuntimeError(
                    f"Word-файл повреждён: {Path(broken_member).name}"
                )
    except zipfile.BadZipFile as error:
        raise RuntimeError(
            "Созданный файл не является документом Word"
        ) from error
    return target

"""Non-destructive access to a conventional DOCX ZIP package."""

from hashlib import sha256
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from .constants import CONTENT_TYPES_PART, DOCUMENT_PART, w_tag


class DocxPackage:
    """Read-only, context-managed access to a DOCX archive."""

    def __init__(self, path: str | Path):
        self.path = Path(path)
        self._archive: ZipFile | None = None

    def __enter__(self):
        if self._archive is not None:
            raise RuntimeError("Package is already open.")

        archive = ZipFile(self.path, "r")

        try:
            names = archive.namelist()

            if len(names) != len(set(names)):
                raise ValueError("Duplicate ZIP entries are not supported.")

            if not {CONTENT_TYPES_PART, DOCUMENT_PART}.issubset(names):
                raise ValueError("Required DOCX parts are missing.")

            self._archive = archive

            if self.xml(DOCUMENT_PART).tag != w_tag("document"):
                raise ValueError("Unsupported main document XML namespace or root.")

        except BaseException:
            archive.close()
            self._archive = None
            raise

        return self

    def __exit__(self, exc_type, exc, traceback):
        if self._archive is not None:
            self._archive.close()
            self._archive = None

    @property
    def archive(self) -> ZipFile:
        if self._archive is None:
            raise RuntimeError("Use DocxPackage inside a with statement.")

        return self._archive

    @property
    def parts(self) -> tuple[str, ...]:
        return tuple(
            info.filename for info in self.archive.infolist() if not info.is_dir()
        )

    def xml(self, part: str) -> etree._Element:
        parser = etree.XMLParser(
            resolve_entities=False,
            no_network=True,
            load_dtd=False,
            recover=False,
        )

        root = etree.fromstring(
            self.archive.read(part),
            parser,
        )

        if root.getroottree().docinfo.doctype:
            raise ValueError(f"Unexpected DTD in {part}.")

        return root

    def digest(self, part: str) -> str:
        digest = sha256()

        with self.archive.open(part) as stream:
            for chunk in iter(
                lambda: stream.read(1024 * 1024),
                b"",
            ):
                digest.update(chunk)

        return digest.hexdigest()

    def media_hashes(self) -> dict[str, str]:
        return {
            part: self.digest(part)
            for part in sorted(self.parts)
            if part.startswith("word/media/")
        }

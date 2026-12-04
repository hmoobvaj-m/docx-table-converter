from hashlib import sha256
from zipfile import ZipFile

import pytest
from docx import Document

from docx_table_converter.constants import DOCUMENT_PART
from docx_table_converter.package import DocxPackage


def test_package_is_read_only(tmp_path):
    path = tmp_path / "source.docx"
    Document().save(path)

    before = sha256(path.read_bytes()).hexdigest()

    with DocxPackage(path) as package:
        assert DOCUMENT_PART in package.parts
        assert package.xml(DOCUMENT_PART).tag.endswith("}document")
        assert package.media_hashes() == {}

    assert sha256(path.read_bytes()).hexdigest() == before


def test_missing_required_parts(tmp_path):
    path = tmp_path / "invalid.docx"

    with ZipFile(path, "w") as archive:
        archive.writestr("other.xml", "<root/>")

    with pytest.raises(ValueError, match="Required DOCX parts"):
        with DocxPackage(path):
            pass


def test_duplicate_parts(tmp_path):
    path = tmp_path / "duplicate.docx"

    with ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", "<root/>")

        with pytest.warns(UserWarning, match="Duplicate name"):
            archive.writestr("word/document.xml", "<root/>")

    with pytest.raises(ValueError, match="Duplicate ZIP"):
        with DocxPackage(path):
            pass

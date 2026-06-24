import os
import tempfile
from collections.abc import Iterator

import docx
import pytest


@pytest.fixture
def sample_docx_path() -> Iterator[str]:
    doc = docx.Document()

    # Intro content before any heading.
    doc.add_paragraph("Document Title")
    doc.add_paragraph("Author Name")

    doc.add_heading("Introduction", level=1)
    doc.add_paragraph("This is the first paragraph of the introduction.")

    doc.add_heading("Details", level=2)
    doc.add_paragraph("This is some detailed text.")

    table = doc.add_table(rows=3, cols=2)
    table.rows[0].cells[0].text = "Header A"
    table.rows[0].cells[1].text = "Header B"
    table.rows[1].cells[0].text = "Val A1"
    table.rows[1].cells[1].text = "Val B1"
    table.rows[2].cells[0].text = "Val A2"
    table.rows[2].cells[1].text = "Val B2"

    temp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
    doc.save(temp.name)
    temp.close()

    yield temp.name

    try:
        os.unlink(temp.name)
    except OSError:
        pass


@pytest.fixture
def header_only_docx_path() -> Iterator[str]:
    """A docx whose only table has a header row and no data rows."""
    doc = docx.Document()
    table = doc.add_table(rows=1, cols=2)
    table.rows[0].cells[0].text = "Header A"
    table.rows[0].cells[1].text = "Header B"

    temp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
    doc.save(temp.name)
    temp.close()

    yield temp.name

    try:
        os.unlink(temp.name)
    except OSError:
        pass

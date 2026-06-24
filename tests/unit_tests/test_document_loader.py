import pytest
from langchain_core.documents import Document

from structured_docx_loader import DocxLoader


def test_invalid_mode_raises() -> None:
    with pytest.raises(ValueError, match="Invalid mode"):
        DocxLoader("does-not-matter.docx", mode="bogus")


def test_invalid_table_format_raises() -> None:
    with pytest.raises(ValueError, match="Invalid table_format"):
        DocxLoader("does-not-matter.docx", table_format="bogus")


def test_invalid_table_extraction_strategy_raises() -> None:
    with pytest.raises(ValueError, match="Invalid table_extraction_strategy"):
        DocxLoader("does-not-matter.docx", table_extraction_strategy="bogus")


def test_missing_file_raises() -> None:
    with pytest.raises(ValueError, match="not a valid file or URL"):
        DocxLoader("this/path/does/not/exist.docx")


def test_single_mode(sample_docx_path: str) -> None:
    loader = DocxLoader(sample_docx_path, mode="single")
    docs = loader.load()

    assert len(docs) == 1
    content = docs[0].page_content

    assert "Document Title" in content
    assert "Author Name" in content
    assert "# Introduction" in content
    assert "This is the first paragraph of the introduction." in content
    assert "## Details" in content
    assert "This is some detailed text." in content

    assert "| Header A | Header B |" in content
    assert "| --- | --- |" in content
    assert "| Val A1 | Val B1 |" in content
    assert "| Val A2 | Val B2 |" in content

    assert docs[0].metadata["source"] == sample_docx_path


def test_lazy_load_yields_documents(sample_docx_path: str) -> None:
    loader = DocxLoader(sample_docx_path, mode="elements")
    docs = list(loader.lazy_load())

    assert all(isinstance(doc, Document) for doc in docs)
    assert docs == loader.load()


def test_sections_mode(sample_docx_path: str) -> None:
    loader = DocxLoader(sample_docx_path, mode="sections")
    docs = loader.load()

    # 1. Intro block before any heading.
    # 2. Heading 1 (Introduction) + its paragraph.
    # 3. Heading 2 (Details) + its paragraph + table.
    assert len(docs) == 3

    assert docs[0].metadata["heading"] == ""
    assert docs[0].metadata["heading_level"] is None
    assert "Document Title" in docs[0].page_content
    assert "Author Name" in docs[0].page_content

    assert docs[1].metadata["heading"] == "Introduction"
    assert docs[1].metadata["heading_level"] == 1
    assert "# Introduction" in docs[1].page_content
    assert "This is the first paragraph of the introduction." in docs[1].page_content

    assert docs[2].metadata["heading"] == "Details"
    assert docs[2].metadata["heading_level"] == 2
    assert "## Details" in docs[2].page_content
    assert "This is some detailed text." in docs[2].page_content
    assert "| Header A | Header B |" in docs[2].page_content


def test_elements_mode(sample_docx_path: str) -> None:
    loader = DocxLoader(sample_docx_path, mode="elements")
    docs = loader.load()

    # 6 paragraphs (2 intro + 2 headings + 2 body) + 1 table block = 7.
    assert len(docs) == 7

    assert docs[0].page_content == "Document Title"
    assert docs[0].metadata["element_type"] == "paragraph"

    assert docs[2].page_content == "Introduction"
    assert docs[2].metadata["style"] == "Heading 1"

    assert docs[6].metadata["element_type"] == "table"
    assert "| Header A | Header B |" in docs[6].page_content


@pytest.mark.parametrize(
    "table_format,expected_snippets",
    [
        ("html", ["<table>", "<td>Header A</td>", "<td>Val A1</td>"]),
    ],
)
def test_html_table_format(
    sample_docx_path: str, table_format: str, expected_snippets: list[str]
) -> None:
    loader = DocxLoader(sample_docx_path, mode="single", table_format=table_format)
    content = loader.load()[0].page_content
    for snippet in expected_snippets:
        assert snippet in content


def test_key_value_table_format_table_strategy(sample_docx_path: str) -> None:
    loader = DocxLoader(
        sample_docx_path,
        mode="single",
        table_format="key_value",
        table_extraction_strategy="table",
    )
    content = loader.load()[0].page_content
    assert "Header A: Val A1, Header B: Val B1" in content
    assert "Header A: Val A2, Header B: Val B2" in content


def test_key_value_table_format_row_strategy(sample_docx_path: str) -> None:
    loader = DocxLoader(
        sample_docx_path,
        mode="single",
        table_format="key_value",
        table_extraction_strategy="row",
    )
    content = loader.load()[0].page_content
    expected = (
        "Header A: Val A1, Header B: Val B1\n\nHeader A: Val A2, Header B: Val B2"
    )
    assert expected in content


def test_elements_mode_table_row_strategy(sample_docx_path: str) -> None:
    loader = DocxLoader(
        sample_docx_path,
        mode="elements",
        table_format="key_value",
        table_extraction_strategy="row",
    )
    docs = loader.load()

    # 6 paragraphs + 2 table data rows = 8 Documents.
    assert len(docs) == 8
    assert docs[-2].page_content == "Header A: Val A1, Header B: Val B1"
    assert docs[-1].page_content == "Header A: Val A2, Header B: Val B2"


def test_key_value_table_with_no_data_rows_is_empty(header_only_docx_path: str) -> None:
    """A table with only a header row produces no key-value pairs."""
    loader = DocxLoader(
        header_only_docx_path,
        mode="elements",
        table_format="key_value",
        table_extraction_strategy="row",
    )
    docs = loader.load()
    assert docs == []
